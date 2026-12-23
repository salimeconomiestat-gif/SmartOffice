import 'dotenv/config';
import express from 'express';
import path from 'node:path';
import fs from 'node:fs';
import vm from 'node:vm';
import {
  initializeDatabase,
  listDocuments,
  searchDocumentsFts,
  getDocumentById,
  createDocument,
  updateDocument,
  deleteDocument,
  listDocumentVersions,
  getAiUsageLogs,
  listResearchReferences,
  createResearchReference,
  deleteResearchReference,
  listTasks,
  createTask,
  updateTask,
  deleteTask,
  listWorkflows,
  createWorkflow,
  deleteWorkflow,
  recordWorkflowRun,
  listWorkflowLogs,
  listDatabaseSchema,
  executeStudioSql,
  listSqlHistory,
  logAgentRun,
  listAgentLogs,
  retrieveKnowledgeChunks,
  recordProvenance,
  listProvenance,
  buildDocumentIntelligenceGraph,
  listRegionalIndicators,
  upsertRegionalIndicator,
  deleteRegionalIndicator,
  detectWorkspaceContradictions,
  listSlideBrandKits,
  saveSlideBrandKit,
  deleteSlideBrandKit,
  listSlideUserTemplates,
  saveSlideUserTemplate,
  deleteSlideUserTemplate,
  listSlideAiProviders,
  updateSlideAiProvider,
  listSlideAiAgents,
  updateSlideAiAgent,
  listSlideGeneratedAssets,
  toggleSlideGeneratedAssetFavorite,
  deleteSlideGeneratedAsset,
  listSlideAgentJobs,
  saveSlideAgentJob,
  listSheetsAnalysisRuns,
  saveSheetsAnalysisRun,
  deleteSheetsAnalysisRun,
} from './server/db.ts';
import {
  runAiAssistantChat,
  generateDocumentHtml,
  transformDocumentHtml,
  generateSpreadsheetAnalysis,
  generatePresentationDeck,
  generateSlideDesignConcepts,
  redesignPresentationDeck,
  regenerateSingleSlide,
  performImageOcr,
  compareDocumentsText,
  generateSqlFromPrompt,
  synthesizeResearchLiterature,
  extractTasksFromMeetingNotes,
  answerKnowledgeRag,
  generateBiBriefing,
} from './server/ai.ts';
import {
  detectHardwareProfile,
  probeSlideAiProvider,
  validateLocalLoopbackEndpoint,
  generateSlideImageAsset,
  suggestImagePromptFromSlide,
  runMultiAgentPresentationPipeline,
  translatePresentationDeck,
} from './server/slideMultiAgent.ts';
import {
  SMART_SHEETS_AGENTS,
  SMART_ECONOMIC_AGENTS,
  SMART_PRO_ECONOMETRIC_AGENTS,
  SMART_ADVANCED_ECONOMETRIC_AGENTS,
  detectQuantitativeRuntimes,
  generateSmartSpreadsheetWorkbook,
  interpretComputedResults,
} from './server/smartSheetsAi.ts';
import { computeDescriptiveStats, runMultipleOls } from './src/engines/econometricsEngine.ts';
import { evaluateCell } from './src/engines/formulaEngine.ts';
import { simulateNationalPolicy } from './src/engines/econSimEngine.ts';
import {
  SMART_PDF_AGENTS,
  runSmartPdfAgent,
  createSmartPdfBlueprint,
} from './server/smartPdfAi.ts';
import {
  ACADEMIC_WRITER_AGENTS,
  INDEXED_DATABASES,
  runAcademicWriterAgent,
  auditManuscriptForIndexedDb,
} from './server/academicAgents.ts';
import {
  FREE_GEMINI_MODELS,
  SPECIALIZED_FREE_MODELS,
  TASK_MODEL_PROFILES,
  getModelHealthSnapshot,
} from './server/aiModelRegistry.ts';
import type {
  AiAgentMode,
  CellData,
  PolicySimulationInput,
  PptxContent,
  RegionalDevIndicator,
  SlideBrandKit,
  SlideItem,
  SlideAiAgentId,
  SlideGenerationSettings,
  SlideImageStylePreset,
  WorkflowStep,
  XlsxContent,
} from './src/types/office.ts';

async function startServer(): Promise<void> {
  await initializeDatabase();

  const app = express();
  app.use(express.json({ limit: '50mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({
      status: 'ok',
      engine: 'smartoffice-server',
      aiConfigured: Boolean(process.env.GEMINI_API_KEY),
    });
  });

  app.get('/api/ai/models', (_req, res) => {
    res.json({
      defaultModel: 'auto',
      freeModels: FREE_GEMINI_MODELS,
      specializedFreeModels: SPECIALIZED_FREE_MODELS,
      taskRouting: TASK_MODEL_PROFILES,
      health: getModelHealthSnapshot(),
    });
  });

  // Workspace Documents CRUD & FTS5 Search
  app.get('/api/documents', (req, res) => {
    const type = typeof req.query.type === 'string' ? req.query.type : undefined;
    const folder = typeof req.query.folder === 'string' ? req.query.folder : undefined;
    const q = typeof req.query.q === 'string' ? req.query.q : '';
    if (q.trim()) {
      res.json({ documents: searchDocumentsFts(q) });
      return;
    }
    res.json({ documents: listDocuments(type, folder) });
  });

  app.get('/api/documents/:id', (req, res) => {
    const doc = getDocumentById(req.params.id);
    if (!doc) {
      res.status(404).json({ error: 'Document not found' });
      return;
    }
    res.json({ document: doc });
  });

  app.post('/api/documents', (req, res) => {
    const { title, type, folder, content } = req.body as {
      title?: string;
      type?: 'docx' | 'xlsx' | 'pptx' | 'pdf' | 'md';
      folder?: string;
      content?: unknown;
    };
    if (!title || !type || !content) {
      res.status(400).json({ error: 'title, type, and content are required' });
      return;
    }
    const created = createDocument({
      title,
      type,
      folder,
      content: content as never,
    });
    res.status(201).json({ document: created });
  });

  app.patch('/api/documents/:id', (req, res) => {
    const updated = updateDocument(req.params.id, req.body);
    if (!updated) {
      res.status(404).json({ error: 'Document not found' });
      return;
    }
    res.json({ document: updated });
  });

  app.delete('/api/documents/:id', (req, res) => {
    const ok = deleteDocument(req.params.id);
    if (!ok) {
      res.status(404).json({ error: 'Document not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.get('/api/documents/:id/versions', (req, res) => {
    res.json({ versions: listDocumentVersions(req.params.id) });
  });

  // AI Endpoints & 10-Mode Agent
  app.get('/api/ai/usage', (_req, res) => {
    res.json(getAiUsageLogs());
  });

  app.get('/api/ai/agent/logs', (_req, res) => {
    res.json({ logs: listAgentLogs() });
  });

  app.post('/api/ai/chat', async (req, res) => {
    const { prompt, mode, model, thinkingDepth, offlineOnly, activeDocId, extraDocIds, history } = req.body as {
      prompt: string;
      mode?: AiAgentMode;
      model?: string;
      thinkingDepth?: 'low' | 'medium' | 'high';
      offlineOnly?: boolean;
      activeDocId?: string;
      extraDocIds?: string[];
      history?: Array<{ role: 'user' | 'assistant'; text: string }>;
    };
    try {
      if (!prompt?.trim()) {
        res.status(400).json({ error: 'Prompt is required' });
        return;
      }

      const activeDoc = activeDocId ? getDocumentById(activeDocId) : null;
      let activeDocContext = activeDoc?.plainText;
      if (activeDoc?.type === 'docx') {
        activeDocContext = (activeDoc.content as { html: string }).html;
      } else if (activeDoc?.type === 'xlsx') {
        activeDocContext = JSON.stringify(activeDoc.content).slice(0, 18000);
      } else if (activeDoc?.type === 'pptx') {
        activeDocContext = JSON.stringify(activeDoc.content).slice(0, 18000);
      } else if (activeDoc?.type === 'md') {
        activeDocContext = (activeDoc.content as { source: string }).source;
      }

      const extraContexts = (extraDocIds || [])
        .filter((id) => id !== activeDocId)
        .map((id) => getDocumentById(id))
        .filter((d): d is NonNullable<typeof d> => d !== null)
        .map((d) => ({ title: d.title, type: d.type, text: d.plainText }));

      const useOffline = Boolean(offlineOnly || !process.env.GEMINI_API_KEY);
      const result = await runAiAssistantChat({
        prompt,
        mode,
        model,
        thinkingDepth,
        offlineOnly: useOffline,
        activeDocTitle: activeDoc?.title,
        activeDocType: activeDoc?.type,
        activeDocContext,
        extraContexts,
        history,
      });

      const prov = recordProvenance({
        sourceType: 'ai_agent',
        sourceRef: result.sources.join(', '),
        targetDocId: activeDocId || 'workspace',
        calculationSummary: `Mode ${mode || 'chat'}: ${result.steps.join(' -> ')}`,
        modelUsed: result.offlineMode ? 'offline-deterministic-engine' : model || 'gemini-4-hydrogen',
        confidenceNote: result.offlineMode
          ? 'Local-first offline extractive retrieval'
          : 'Grounded cloud synthesis',
        offlineMode: result.offlineMode,
      });

      logAgentRun({
        mode: mode || 'chat',
        prompt,
        stepsSummary: result.steps.join(' -> '),
        status: 'completed',
      });

      res.json({ ...result, provenanceId: prov.id });
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'AI request failed';
      logAgentRun({
        mode: mode || 'chat',
        prompt: prompt || '',
        stepsSummary: message,
        status: 'error',
      });
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/docx/generate', async (req, res) => {
    try {
      const { prompt, language, model } = req.body as { prompt: string; language?: string; model?: string };
      const result = await generateDocumentHtml({ prompt, language, model });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Document generation failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/docx/transform', async (req, res) => {
    try {
      const { html, operation, model } = req.body as {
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
      };
      const result = await transformDocumentHtml({ html, operation, model });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Document transformation failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/xlsx/analyze', async (req, res) => {
    try {
      const { prompt, sheetSnapshot, model } = req.body as {
        prompt: string;
        sheetSnapshot: string;
        model?: string;
      };
      const result = await generateSpreadsheetAnalysis({ prompt, sheetSnapshot, model });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Spreadsheet analysis failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/pptx/generate', async (req, res) => {
    try {
      const { prompt, slideCount, language, sourceDocId, preferredPresetId, model } = req.body as {
        prompt: string;
        slideCount?: number;
        language?: string;
        sourceDocId?: string;
        preferredPresetId?: string;
        model?: string;
      };
      const sourceDoc = sourceDocId ? getDocumentById(sourceDocId) : null;
      const result = await generatePresentationDeck({
        prompt,
        slideCount,
        language,
        sourceDocumentText: sourceDoc?.plainText,
        preferredPresetId,
        model,
      });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Presentation generation failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/pptx/concepts', async (req, res) => {
    try {
      const { deckTitle, deckSummary, goalStyle, model } = req.body as {
        deckTitle: string;
        deckSummary: string;
        goalStyle?: string;
        model?: string;
      };
      const result = await generateSlideDesignConcepts({ deckTitle, deckSummary, goalStyle, model });
      res.json(result);
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Concept proposal failed' });
    }
  });

  app.post('/api/ai/pptx/redesign', async (req, res) => {
    try {
      const { deck, targetStyle, presetId, preserveContent, model } = req.body as {
        deck: PptxContent;
        targetStyle: string;
        presetId: string;
        preserveContent?: boolean;
        model?: string;
      };
      const result = await redesignPresentationDeck({
        deck,
        targetStyle,
        presetId,
        preserveContent: preserveContent !== false,
        model,
      });
      res.json(result);
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Presentation redesign failed' });
    }
  });

  app.post('/api/ai/pptx/regenerate-slide', async (req, res) => {
    try {
      const { slide, instruction, action, model } = req.body as {
        slide: SlideItem;
        instruction: string;
        action: 'regenerate' | 'paragraph_to_diagram' | 'generate_svg_illustration' | 'balance_layout';
        model?: string;
      };
      const result = await regenerateSingleSlide({ slide, instruction, action, model });
      res.json(result);
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Single slide update failed' });
    }
  });

  // ---------- Smart Slides Brand Kits & Custom Templates ----------
  app.get('/api/slides/brand-kits', (_req, res) => {
    res.json({ kits: listSlideBrandKits() });
  });

  app.post('/api/slides/brand-kits', (req, res) => {
    const body = req.body as Omit<SlideBrandKit, 'id' | 'createdAt'> & { id?: string };
    if (!body.name?.trim()) {
      res.status(400).json({ error: 'Brand kit name is required' });
      return;
    }
    const saved = saveSlideBrandKit(body);
    res.status(201).json({ kit: saved });
  });

  app.delete('/api/slides/brand-kits/:id', (req, res) => {
    const deleted = deleteSlideBrandKit(req.params.id);
    if (!deleted) {
      res.status(400).json({ error: 'Cannot delete system kit or kit not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.get('/api/slides/templates', (_req, res) => {
    res.json({ templates: listSlideUserTemplates() });
  });

  app.post('/api/slides/templates', (req, res) => {
    const body = req.body as {
      id?: string;
      name: string;
      category?: string;
      industry?: string;
      style?: string;
      scope?: 'my_design' | 'organization';
      presetId?: string;
      deck: PptxContent;
    };
    if (!body.name?.trim() || !body.deck) {
      res.status(400).json({ error: 'Template name and deck content are required' });
      return;
    }
    const saved = saveSlideUserTemplate({
      id: body.id,
      name: body.name.trim(),
      category: body.category || 'Custom',
      industry: body.industry || 'Enterprise',
      style: body.style || 'Executive',
      scope: body.scope === 'organization' ? 'organization' : 'my_design',
      presetId: body.presetId || body.deck.presetId || 'smartoffice-signature',
      deck: body.deck,
    });
    res.status(201).json({ template: saved });
  });

  app.delete('/api/slides/templates/:id', (req, res) => {
    const deleted = deleteSlideUserTemplate(req.params.id);
    if (!deleted) {
      res.status(404).json({ error: 'Template not found' });
      return;
    }
    res.json({ deleted: true });
  });

  // ---------- Smart Slides AI Studio: Multi-Agent, Model Center, Hardware & Image Studio ----------
  app.get('/api/slides-ai/hardware', (_req, res) => {
    res.json({ hardware: detectHardwareProfile() });
  });

  app.get('/api/slides-ai/providers', (_req, res) => {
    res.json({ providers: listSlideAiProviders() });
  });

  app.patch('/api/slides-ai/providers/:id', (req, res) => {
    const { endpointUrl, defaultModel, enabled } = req.body as {
      endpointUrl?: string;
      defaultModel?: string;
      enabled?: boolean;
    };
    if (endpointUrl !== undefined) {
      const check = validateLocalLoopbackEndpoint(endpointUrl);
      if (!check.ok) {
        res.status(400).json({ error: check.error || 'Invalid local endpoint URL.' });
        return;
      }
    }
    const updated = updateSlideAiProvider(req.params.id, { endpointUrl, defaultModel, enabled });
    if (!updated) {
      res.status(404).json({ error: 'Provider not found' });
      return;
    }
    res.json({ provider: updated });
  });

  app.post('/api/slides-ai/providers/:id/probe', async (req, res) => {
    try {
      const updated = await probeSlideAiProvider(req.params.id);
      if (!updated) {
        res.status(404).json({ error: 'Provider not found' });
        return;
      }
      res.json({ provider: updated });
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Probe failed' });
    }
  });

  app.get('/api/slides-ai/agents', (_req, res) => {
    res.json({ agents: listSlideAiAgents() });
  });

  app.patch('/api/slides-ai/agents/:id', (req, res) => {
    const { enabled, preferredProviderId } = req.body as {
      enabled?: boolean;
      preferredProviderId?: string;
    };
    const updated = updateSlideAiAgent(req.params.id as SlideAiAgentId, { enabled, preferredProviderId });
    if (!updated) {
      res.status(404).json({ error: 'Agent not found' });
      return;
    }
    res.json({ agent: updated });
  });

  app.get('/api/slides-ai/jobs', (_req, res) => {
    res.json({ jobs: listSlideAgentJobs(25) });
  });

  app.post('/api/slides-ai/jobs/:id/cancel', (req, res) => {
    const job = listSlideAgentJobs(50).find((j) => j.id === req.params.id);
    if (!job) {
      res.status(404).json({ error: 'Job not found' });
      return;
    }
    const updated = saveSlideAgentJob({
      ...job,
      status: 'cancelled',
      finishedAt: new Date().toISOString(),
    });
    res.json({ job: updated });
  });

  app.post('/api/slides-ai/generate-deck', async (req, res) => {
    try {
      const body = req.body as Partial<SlideGenerationSettings>;
      if (!body.prompt?.trim()) {
        res.status(400).json({ error: 'Presentation topic or prompt is required.' });
        return;
      }
      const settings: SlideGenerationSettings = {
        prompt: body.prompt.trim(),
        workflowId: body.workflowId || 'topic_to_slides',
        generationMode: body.generationMode || 'complete',
        visualStyle: body.visualStyle || 'Corporate Premium',
        language: body.language || 'English',
        slideCount: Math.min(Math.max(Number(body.slideCount || 10), 3), 40),
        audience: body.audience || 'Executive & Technical Stakeholders',
        complexity: body.complexity || 'executive',
        durationMinutes: Math.min(Math.max(Number(body.durationMinutes || 15), 3), 120),
        textDensity: body.textDensity || 'balanced',
        citationStyle: body.citationStyle || 'APA',
        executionMode: body.executionMode || 'local_only',
        includeImages: body.includeImages !== false,
        includeCharts: body.includeCharts !== false,
        includeDiagrams: body.includeDiagrams !== false,
        includeReferences: body.includeReferences !== false,
        includeGlossary: Boolean(body.includeGlossary),
        includeQuiz: Boolean(body.includeQuiz),
        sourceDocIds: Array.isArray(body.sourceDocIds) ? body.sourceDocIds : [],
        preferredPresetId: body.preferredPresetId,
      };
      const result = await runMultiAgentPresentationPipeline(settings);
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Multi-agent presentation failed' });
    }
  });

  app.get('/api/slides-ai/assets', (_req, res) => {
    res.json({ assets: listSlideGeneratedAssets(60) });
  });

  app.post('/api/slides-ai/assets/generate', async (req, res) => {
    try {
      const body = req.body as {
        prompt: string;
        negativePrompt?: string;
        stylePreset?: SlideImageStylePreset;
        aspectRatio?: '16:9' | '4:3' | '1:1' | '3:4';
        seed?: number;
        providerId?: string;
        count?: number;
      };
      if (!body.prompt?.trim()) {
        res.status(400).json({ error: 'Image prompt is required.' });
        return;
      }
      const result = await generateSlideImageAsset({
        prompt: body.prompt.trim(),
        negativePrompt: body.negativePrompt,
        stylePreset: body.stylePreset || 'corporate',
        aspectRatio: body.aspectRatio || '16:9',
        seed: body.seed,
        providerId: body.providerId,
        count: body.count || 1,
      });
      res.status(201).json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Image generation failed' });
    }
  });

  app.patch('/api/slides-ai/assets/:id/favorite', (req, res) => {
    const asset = toggleSlideGeneratedAssetFavorite(req.params.id);
    if (!asset) {
      res.status(404).json({ error: 'Asset not found' });
      return;
    }
    res.json({ asset });
  });

  app.delete('/api/slides-ai/assets/:id', (req, res) => {
    const ok = deleteSlideGeneratedAsset(req.params.id);
    if (!ok) {
      res.status(404).json({ error: 'Asset not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.post('/api/slides-ai/assets/suggest-prompt', async (req, res) => {
    try {
      const { title, subtitle, bullets, visualStyle, useCloud } = req.body as {
        title: string;
        subtitle?: string;
        bullets?: string[];
        visualStyle?: string;
        useCloud?: boolean;
      };
      const result = await suggestImagePromptFromSlide({
        title: title || 'Presentation Slide',
        subtitle,
        bullets,
        visualStyle,
        useCloud: Boolean(useCloud),
      });
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Prompt suggestion failed' });
    }
  });

  app.post('/api/slides-ai/translate-deck', async (req, res) => {
    try {
      const { deck, targetLanguage, useCloud } = req.body as {
        deck: PptxContent;
        targetLanguage: 'English' | 'Arabic' | 'French' | 'Spanish';
        useCloud?: boolean;
      };
      if (!deck || !targetLanguage) {
        res.status(400).json({ error: 'deck and targetLanguage are required' });
        return;
      }
      const result = await translatePresentationDeck({
        deck,
        targetLanguage,
        useCloud: Boolean(useCloud),
      });
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Deck translation failed' });
    }
  });

  // ---------- Smart Sheets AI (Runtimes, 7 Agents, History, Generator, Grounded Interpretation) ----------
  app.get('/api/sheets-ai/runtimes', (_req, res) => {
    res.json({ runtimes: detectQuantitativeRuntimes() });
  });

  app.get('/api/sheets-ai/agents', (_req, res) => {
    res.json({ agents: SMART_SHEETS_AGENTS });
  });

  app.get('/api/sheets-ai/economic-agents', (_req, res) => {
    res.json({ agents: SMART_ECONOMIC_AGENTS });
  });

  app.get('/api/sheets-ai/pro-econometrics-agents', (_req, res) => {
    res.json({ agents: SMART_PRO_ECONOMETRIC_AGENTS });
  });

  app.get('/api/sheets-ai/advanced-econometrics-agents', (_req, res) => {
    res.json({ agents: SMART_ADVANCED_ECONOMETRIC_AGENTS });
  });

  app.get('/api/sheets-ai/runs', (_req, res) => {
    res.json({ runs: listSheetsAnalysisRuns(50) });
  });

  app.post('/api/sheets-ai/runs', (req, res) => {
    const body = req.body as {
      docTitle?: string;
      section?: string;
      method?: string;
      engineUsed?: string;
      researchQuestion?: string;
      paramsJson?: Record<string, unknown>;
      resultsJson?: Record<string, unknown>;
      reproducibleScript?: string;
    };
    if (!body.method?.trim()) {
      res.status(400).json({ error: 'Analysis method name is required.' });
      return;
    }
    const saved = saveSheetsAnalysisRun({
      docTitle: body.docTitle || 'Active Workbook',
      section: body.section || 'Econometrics Lab',
      method: body.method.trim(),
      engineUsed: body.engineUsed || 'SmartOffice+ TypeScript Engine',
      researchQuestion: body.researchQuestion || '',
      paramsJson: body.paramsJson || {},
      resultsJson: body.resultsJson || {},
      reproducibleScript: body.reproducibleScript || '',
    });
    res.status(201).json({ run: saved });
  });

  app.delete('/api/sheets-ai/runs/:id', (req, res) => {
    const ok = deleteSheetsAnalysisRun(req.params.id);
    if (!ok) {
      res.status(404).json({ error: 'Run not found' });
      return;
    }
    res.json({ ok: true });
  });

  app.post('/api/sheets-ai/generate-spreadsheet', async (req, res) => {
    try {
      const body = req.body as {
        prompt?: string;
        templateKind?: 'econometrics' | 'finance' | 'survey' | 'sales' | 'macro_panel';
        useCloud?: boolean;
      };
      const result = await generateSmartSpreadsheetWorkbook({
        prompt: body.prompt || 'Macroeconomic Research Dataset',
        templateKind: body.templateKind || 'econometrics',
        useCloud: Boolean(body.useCloud),
      });
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Spreadsheet generation failed' });
    }
  });

  app.post('/api/sheets-ai/interpret', async (req, res) => {
    try {
      const body = req.body as {
        method?: string;
        computedSummary?: string;
        language?: 'English' | 'Arabic' | 'French';
        useCloud?: boolean;
      };
      if (!body.method || !body.computedSummary) {
        res.status(400).json({ error: 'method and computedSummary are required.' });
        return;
      }
      const result = await interpretComputedResults({
        method: body.method,
        computedSummary: body.computedSummary,
        language: body.language || 'Arabic',
        useCloud: Boolean(body.useCloud),
      });
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Interpretation failed' });
    }
  });

  app.post('/api/ai/pdf/ocr', async (req, res) => {
    try {
      const { imageBase64, language, model } = req.body as {
        imageBase64: string;
        language?: string;
        model?: string;
      };
      if (!imageBase64) {
        res.status(400).json({ error: 'imageBase64 is required' });
        return;
      }
      const result = await performImageOcr({ imageBase64, language, model });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'PDF OCR failed';
      res.status(500).json({ error: message });
    }
  });

  // ---------- Smart PDF AI Studio Routes (26 Agents & Document Creator) ----------
  app.get('/api/pdf-ai/agents', (_req, res) => {
    res.json({
      count: SMART_PDF_AGENTS.length,
      agents: SMART_PDF_AGENTS,
    });
  });

  app.post('/api/pdf-ai/agent-run', async (req, res) => {
    try {
      const body = req.body as {
        agentId?: string;
        prompt?: string;
        documentText?: string;
        fileName?: string;
        pageCount?: number;
        targetLanguage?: string;
        model?: string;
      };
      if (!body.agentId || typeof body.agentId !== 'string') {
        res.status(400).json({ error: 'agentId is required.' });
        return;
      }
      const result = await runSmartPdfAgent({
        agentId: body.agentId,
        prompt: String(body.prompt || ''),
        documentText: String(body.documentText || ''),
        fileName: String(body.fileName || 'Document.pdf'),
        pageCount: Number(body.pageCount) || 0,
        targetLanguage: body.targetLanguage ? String(body.targetLanguage) : undefined,
        model: body.model ? String(body.model) : undefined,
      });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Smart PDF agent run failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/pdf-ai/create-document', async (req, res) => {
    try {
      const body = req.body as {
        prompt?: string;
        templateId?: string;
        language?: 'ar' | 'en' | 'fr';
        pageTarget?: number;
        sourceText?: string;
        model?: string;
      };
      if (!body.prompt || !String(body.prompt).trim()) {
        res.status(400).json({ error: 'prompt is required to create a document blueprint.' });
        return;
      }
      const lang = body.language === 'ar' || body.language === 'fr' ? body.language : 'en';
      const result = await createSmartPdfBlueprint({
        prompt: String(body.prompt),
        templateId: String(body.templateId || 'executive_report'),
        language: lang,
        pageTarget: Number(body.pageTarget) || 5,
        sourceText: body.sourceText ? String(body.sourceText) : undefined,
        model: body.model ? String(body.model) : undefined,
      });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'AI PDF document creation failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/docx/compare', async (req, res) => {
    try {
      const { docAId, docBId, model } = req.body as {
        docAId: string;
        docBId: string;
        model?: string;
      };
      const docA = getDocumentById(docAId);
      const docB = getDocumentById(docBId);
      if (!docA || !docB) {
        res.status(404).json({ error: 'One or both documents not found' });
        return;
      }
      const result = await compareDocumentsText({
        docATitle: docA.title,
        docAText: docA.plainText,
        docBTitle: docB.title,
        docBText: docB.plainText,
        model,
      });
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Document comparison failed';
      res.status(500).json({ error: message });
    }
  });

  // ---------- Smart Writer Academic & Indexed-Database AI Agents ----------
  app.get('/api/ai/writer/academic-agents', (_req, res) => {
    res.json({
      count: ACADEMIC_WRITER_AGENTS.length,
      agents: ACADEMIC_WRITER_AGENTS,
      databases: INDEXED_DATABASES,
    });
  });

  app.post('/api/ai/writer/academic-run', async (req, res) => {
    try {
      const body = req.body as {
        agentId?: string;
        databaseId?: string;
        prompt?: string;
        language?: 'Auto' | 'Arabic' | 'English' | 'French';
        citationStyle?: 'APA' | 'IEEE' | 'Vancouver' | 'Chicago' | 'Harvard' | 'Springer';
        depth?: 'concise' | 'standard' | 'comprehensive';
        discipline?: string;
        activeDocId?: string;
        activeDocTitle?: string;
        activeDocText?: string;
        groundWithLibrary?: boolean;
        model?: string;
        offlineOnly?: boolean;
      };
      if (!body.agentId) {
        res.status(400).json({ error: 'agentId is required.' });
        return;
      }
      let workspaceRefsText = '';
      if (body.groundWithLibrary !== false) {
        const refs = listResearchReferences();
        if (refs.length > 0) {
          workspaceRefsText = refs
            .map(
              (r) =>
                `[${r.citationKey}] ${r.authors} (${r.year}). "${r.title}". ${r.journal}. DOI:${r.doi || 'N/A'}. Abstract: ${r.abstract}`
            )
            .join('\n');
        }
      }
      const result = await runAcademicWriterAgent({
        agentId: String(body.agentId),
        databaseId: body.databaseId ? String(body.databaseId) : undefined,
        prompt: String(body.prompt || ''),
        language: body.language,
        citationStyle: body.citationStyle,
        depth: body.depth,
        discipline: body.discipline,
        activeDocTitle: body.activeDocTitle,
        activeDocText: body.activeDocText,
        workspaceRefsText,
        model: body.model,
        offlineOnly: Boolean(body.offlineOnly),
      });
      logAgentRun({
        mode: 'research',
        prompt: `[Academic Writer: ${result.agentName} | ${result.databaseName}] ${String(body.prompt || '').slice(0, 180)}`,
        stepsSummary: result.agentSteps.join(' -> '),
        status: 'completed',
      });
      if (body.activeDocId) {
        recordProvenance({
          sourceType: 'ai_agent',
          sourceRef: `${result.agentName} (${result.databaseName})`,
          targetDocId: body.activeDocId,
          calculationSummary: result.summary,
          modelUsed: result.modelUsed,
          confidenceNote: result.warnings.join(' | ') || 'Indexed standard rubric applied',
          offlineMode: result.modelUsed.startsWith('offline'),
        });
      }
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Academic writer agent failed';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/ai/writer/academic-audit', async (req, res) => {
    try {
      const body = req.body as {
        title?: string;
        html?: string;
        databaseId?: string;
        language?: 'Auto' | 'Arabic' | 'English' | 'French';
        model?: string;
        offlineOnly?: boolean;
      };
      if (!body.html) {
        res.status(400).json({ error: 'html is required to audit manuscript.' });
        return;
      }
      const audit = await auditManuscriptForIndexedDb({
        title: String(body.title || 'Untitled Manuscript'),
        html: String(body.html),
        databaseId: body.databaseId,
        language: body.language,
        model: body.model,
        offlineOnly: Boolean(body.offlineOnly),
      });
      res.json(audit);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Academic manuscript audit failed';
      res.status(500).json({ error: message });
    }
  });

  // ---------- Database Studio API ----------
  app.get('/api/db/schema', (req, res) => {
    const target = req.query.target === 'sandbox_rw' ? 'sandbox_rw' : 'workspace_ro';
    res.json({ target, tables: listDatabaseSchema(target) });
  });

  app.get('/api/db/history', (_req, res) => {
    res.json({ history: listSqlHistory() });
  });

  app.post('/api/db/query', (req, res) => {
    try {
      const { target, sql } = req.body as { target?: 'workspace_ro' | 'sandbox_rw'; sql?: string };
      const resolvedTarget = target === 'sandbox_rw' ? 'sandbox_rw' : 'workspace_ro';
      const result = executeStudioSql(resolvedTarget, String(sql || ''));
      res.json(result);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'SQL execution failed';
      res.status(400).json({ error: message });
    }
  });

  app.post('/api/ai/sql', async (req, res) => {
    try {
      const { prompt, target, model } = req.body as {
        prompt: string;
        target?: 'workspace_ro' | 'sandbox_rw';
        model?: string;
      };
      const resolvedTarget = target === 'sandbox_rw' ? 'sandbox_rw' : 'workspace_ro';
      const schema = listDatabaseSchema(resolvedTarget)
        .map((t) => `${t.table} (${t.columns.map((c) => `${c.name}:${c.type}`).join(', ')})`)
        .join('\n');
      const result = await generateSqlFromPrompt({ prompt, schemaSummary: schema, target: resolvedTarget, model });
      res.json(result);
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'AI SQL generation failed' });
    }
  });

  // ---------- Research Studio API ----------
  app.get('/api/research/references', (_req, res) => {
    res.json({ references: listResearchReferences() });
  });

  app.post('/api/research/references', (req, res) => {
    const body = req.body as {
      citationKey: string;
      title: string;
      authors: string;
      year: string;
      journal?: string;
      doi?: string;
      abstract?: string;
      tags?: string;
    };
    if (!body.citationKey || !body.title || !body.authors || !body.year) {
      res.status(400).json({ error: 'citationKey, title, authors, and year are required' });
      return;
    }
    const created = createResearchReference({
      citationKey: body.citationKey,
      title: body.title,
      authors: body.authors,
      year: body.year,
      journal: body.journal || '',
      doi: body.doi || '',
      abstract: body.abstract || '',
      tags: body.tags || '',
    });
    res.status(201).json({ reference: created });
  });

  app.delete('/api/research/references/:id', (req, res) => {
    const deleted = deleteResearchReference(req.params.id);
    if (!deleted) {
      res.status(404).json({ error: 'Reference not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.post('/api/ai/research/synthesize', async (req, res) => {
    try {
      const { topic, model } = req.body as { topic: string; model?: string };
      const refs = listResearchReferences();
      const referencesText = refs
        .map((r) => `[${r.citationKey}] ${r.authors} (${r.year}). "${r.title}". ${r.journal}. DOI:${r.doi}. Abstract: ${r.abstract}`)
        .join('\n');
      const docs = listDocuments()
        .slice(0, 6)
        .map((d) => getDocumentById(d.id))
        .filter((d): d is NonNullable<typeof d> => Boolean(d))
        .map((d) => `[Document: ${d.title}] ${d.plainText.slice(0, 1500)}`)
        .join('\n');
      const result = await synthesizeResearchLiterature({
        topic,
        referencesText,
        workspaceDocsText: docs,
        model,
      });
      res.json(result);
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Research synthesis failed' });
    }
  });

  // ---------- Tasks & Meeting Extraction API ----------
  app.get('/api/tasks', (_req, res) => {
    res.json({ tasks: listTasks() });
  });

  app.post('/api/tasks', (req, res) => {
    const body = req.body as {
      title: string;
      description?: string;
      status?: 'todo' | 'in_progress' | 'review' | 'done';
      priority?: 'low' | 'medium' | 'high';
      dueDate?: string;
      linkedDocId?: string;
    };
    if (!body.title?.trim()) {
      res.status(400).json({ error: 'Task title is required' });
      return;
    }
    res.status(201).json({ task: createTask(body) });
  });

  app.patch('/api/tasks/:id', (req, res) => {
    const updated = updateTask(req.params.id, req.body);
    if (!updated) {
      res.status(404).json({ error: 'Task not found' });
      return;
    }
    res.json({ task: updated });
  });

  app.delete('/api/tasks/:id', (req, res) => {
    const deleted = deleteTask(req.params.id);
    if (!deleted) {
      res.status(404).json({ error: 'Task not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.post('/api/ai/tasks/extract', async (req, res) => {
    try {
      const { notes, model } = req.body as { notes: string; model?: string };
      if (!notes?.trim()) {
        res.status(400).json({ error: 'Meeting notes required' });
        return;
      }
      const extracted = await extractTasksFromMeetingNotes({ notes, model });
      const createdTasks = extracted.tasks.map((t) =>
        createTask({
          title: t.title,
          description: t.description,
          priority: t.priority === 'high' || t.priority === 'low' ? t.priority : 'medium',
          dueDate: t.dueDate,
        })
      );
      res.json({ summary: extracted.summary, createdTasks });
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Task extraction failed' });
    }
  });

  // ---------- Workflows & Sandboxed JS Macro Execution ----------
  app.get('/api/workflows', (_req, res) => {
    res.json({ workflows: listWorkflows() });
  });

  app.get('/api/workflows/logs', (_req, res) => {
    res.json({ logs: listWorkflowLogs() });
  });

  app.post('/api/workflows', (req, res) => {
    const { name, description, triggerType, steps } = req.body as {
      name: string;
      description?: string;
      triggerType?: 'manual' | 'on_import' | 'scheduled';
      steps: WorkflowStep[];
    };
    if (!name?.trim() || !Array.isArray(steps) || steps.length === 0) {
      res.status(400).json({ error: 'name and at least one workflow step are required' });
      return;
    }
    res.status(201).json({ workflow: createWorkflow({ name, description: description || '', triggerType, steps }) });
  });

  app.delete('/api/workflows/:id', (req, res) => {
    const ok = deleteWorkflow(req.params.id);
    if (!ok) {
      res.status(404).json({ error: 'Workflow not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.post('/api/workflows/:id/run', async (req, res) => {
    const wf = listWorkflows().find((w) => w.id === req.params.id);
    if (!wf) {
      res.status(404).json({ error: 'Workflow not found' });
      return;
    }
    const { confirmedSandbox } = (req.body || {}) as { confirmedSandbox?: boolean };
    const hasJsStep = wf.steps.some((s) => s.kind === 'js_transform');
    if (hasJsStep && !confirmedSandbox) {
      res.status(400).json({ error: 'Explicit authorization required before executing sandboxed JavaScript macros.' });
      return;
    }

    const stepOutputs: string[] = [];
    let createdDocId: string | undefined;

    try {
      for (const step of wf.steps) {
        if (step.kind === 'search_docs') {
          const hits = searchDocumentsFts(step.config.query || 'Forecast');
          stepOutputs.push(`FTS5 matched ${hits.length} doc(s): ${hits.map((h) => h.title).join(', ')}`);
        } else if (step.kind === 'run_formula_audit') {
          const sheets = listDocuments('xlsx');
          let formulaCount = 0;
          let cellCount = 0;
          for (const s of sheets) {
            const full = getDocumentById(s.id);
            const content = full?.content as { sheets?: Array<{ cells: Record<string, { raw: string }> }> } | undefined;
            for (const tab of content?.sheets || []) {
              const vals = Object.values(tab.cells || {});
              cellCount += vals.length;
              formulaCount += vals.filter((c) => c.raw.startsWith('=')).length;
            }
          }
          stepOutputs.push(`Audited ${sheets.length} workbook(s), ${cellCount} cells, ${formulaCount} live formulas.`);
        } else if (step.kind === 'ai_report_docx') {
          const title = step.config.title || `${wf.name} Output`;
          const created = createDocument({
            title,
            type: 'docx',
            folder: 'Automation',
            content: {
              headerText: 'SmartOffice+ Automation Pipeline',
              footerText: 'Generated Automatically',
              showPageNumbers: true,
              margins: 'normal',
              direction: 'ltr',
              html: `<h1>${title}</h1><p>Automated pipeline execution timestamp: ${new Date().toISOString()}</p><h2>Pipeline Step Outputs</h2><ul>${stepOutputs
                .map((o) => `<li>${o}</li>`)
                .join('')}</ul>`,
            },
          });
          createdDocId = created.id;
          stepOutputs.push(`Generated Word report "${created.title}" (${created.id}).`);
        } else if (step.kind === 'js_transform') {
          const code = step.config.code || '({ status: "ok" })';
          const sandboxContext = vm.createContext({
            Math,
            JSON,
            Date,
            Number,
            String,
            Array,
            Object,
          });
          const result = vm.runInNewContext(code, sandboxContext, { timeout: 300 });
          stepOutputs.push(`Sandbox macro result: ${JSON.stringify(result)}`);
        }
      }

      const summary = stepOutputs.join(' | ');
      recordWorkflowRun(wf.id, wf.name, 'success', summary);
      res.json({ status: 'success', outputs: stepOutputs, createdDocId });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'Workflow failed';
      recordWorkflowRun(wf.id, wf.name, 'error', msg);
      res.status(500).json({ error: msg });
    }
  });

  // ---------- Knowledge RAG & BI Briefing API ----------
  app.post('/api/knowledge/search', (req, res) => {
    const { query } = req.body as { query?: string };
    const chunks = retrieveKnowledgeChunks(String(query || ''), 10);
    res.json({ chunks });
  });

  app.post('/api/knowledge/ask', async (req, res) => {
    try {
      const { question, model, offlineOnly } = req.body as {
        question: string;
        model?: string;
        offlineOnly?: boolean;
      };
      if (!question?.trim()) {
        res.status(400).json({ error: 'Question is required' });
        return;
      }
      const chunks = retrieveKnowledgeChunks(question, 8);
      const useOffline = Boolean(offlineOnly || !process.env.GEMINI_API_KEY);
      const result = await answerKnowledgeRag({ question, chunks, model, offlineOnly: useOffline });
      recordProvenance({
        sourceType: 'knowledge_rag',
        sourceRef: chunks.slice(0, 4).map((c) => c.title).join(', ') || 'SQLite FTS5',
        targetDocId: chunks[0]?.docId || 'workspace',
        calculationSummary: `RAG Question: "${question.slice(0, 80)}" -> ${result.citations.length} source citations`,
        modelUsed: result.offlineMode ? 'offline-fts5-rag' : model || 'gemini-4-hydrogen',
        confidenceNote: 'Verifiable document chunk retrieval',
        offlineMode: result.offlineMode,
      });
      res.json({ ...result, chunks });
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Knowledge RAG query failed' });
    }
  });

  app.post('/api/ai/bi/brief', async (req, res) => {
    try {
      const { kpiSummary, model } = req.body as { kpiSummary: string; model?: string };
      const result = await generateBiBriefing({ kpiSummary, model });
      res.json(result);
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'BI briefing failed' });
    }
  });

  // ---------- Global Innovation Hub: Document Intelligence Graph, Provenance Ledger, Benchmarks & Flagship Pipeline ----------
  app.get('/api/graph', (_req, res) => {
    res.json(buildDocumentIntelligenceGraph());
  });

  app.get('/api/provenance', (_req, res) => {
    res.json({ records: listProvenance(50) });
  });

  app.get('/api/innovation/benchmark', (_req, res) => {
    const tFts0 = performance.now();
    const ftsHits = searchDocumentsFts('Algeria');
    const ftsLatencyMs = Number((performance.now() - tFts0).toFixed(3));

    const tGraph0 = performance.now();
    const graph = buildDocumentIntelligenceGraph();
    const graphBuildMs = Number((performance.now() - tGraph0).toFixed(3));

    const tSql0 = performance.now();
    const sqlRes = executeStudioSql('sandbox_rw', 'SELECT COUNT(*) AS cnt FROM regional_indicators;');
    const sqlLatencyMs = Number((performance.now() - tSql0).toFixed(3));

    const tOls0 = performance.now();
    const xSample = [42.5, 68.0, 31.4, 24.8, 52.0];
    const ySample = [54.8, 79.2, 46.2, 29.5, 61.5];
    const ols = runMultipleOls(ySample, [{ name: 'Baseline2025', values: xSample }]);
    const olsLatencyMs = Number((performance.now() - tOls0).toFixed(3));

    res.json({
      measuredAt: new Date().toISOString(),
      runtime: 'Node.js + Express + node:sqlite (WAL)',
      ftsLatencyMs,
      ftsHitsCount: ftsHits.length,
      graphBuildMs,
      graphNodes: graph.nodes.length,
      graphEdges: graph.edges.length,
      sqlLatencyMs,
      sandboxRowCount: Number(sqlRes.rows[0]?.cnt ?? 0),
      olsLatencyMs,
      olsSampleR2: Number(ols.rSquared.toFixed(6)),
    });
  });

  app.post('/api/innovation/flagship-demo', async (req, res) => {
    const started = performance.now();
    try {
      const { sheetDocId, topic, offlineOnly } = (req.body || {}) as {
        sheetDocId?: string;
        topic?: string;
        offlineOnly?: boolean;
      };
      const useOffline = Boolean(offlineOnly || !process.env.GEMINI_API_KEY);
      const steps: Array<{ step: string; detail: string; ms: number }> = [];

      // Step 1: Ingest Sheet + Research References + Knowledge Reports
      const t1 = performance.now();
      const xlsxDocs = listDocuments('xlsx');
      const targetSheetMeta =
        (sheetDocId ? xlsxDocs.find((d) => d.id === sheetDocId) : undefined) || xlsxDocs[0];
      if (!targetSheetMeta) {
        res.status(400).json({ error: 'No spreadsheet found in workspace to run flagship pipeline.' });
        return;
      }
      const sheetDoc = getDocumentById(targetSheetMeta.id)!;
      const xlsxContent = sheetDoc.content as XlsxContent;
      const activeSheet = xlsxContent.sheets[0];
      const cells: Record<string, CellData> = activeSheet?.cells || {};

      const refs = listResearchReferences();
      const textReports = listDocuments('docx').slice(0, 2);
      steps.push({
        step: '1. Multi-Source Ingestion',
        detail: `Loaded "${sheetDoc.title}", ${refs.length} verified citation(s), and ${textReports.length} report(s).`,
        ms: Number((performance.now() - t1).toFixed(2)),
      });

      // Step 2: Deterministic Formula Evaluation & OLS Regression
      const t2 = performance.now();
      const labels: string[] = [];
      const xSeries: number[] = [];
      const ySeries: number[] = [];

      for (let r = 2; r <= 30; r++) {
        const lbl = evaluateCell(`A${r}`, cells);
        const xVal = evaluateCell(`B${r}`, cells);
        const yVal = evaluateCell(`C${r}`, cells);
        if (
          typeof lbl === 'string' &&
          lbl.trim() &&
          !/total/i.test(lbl) &&
          typeof xVal === 'number' &&
          typeof yVal === 'number'
        ) {
          labels.push(lbl);
          xSeries.push(xVal);
          ySeries.push(yVal);
        }
      }

      if (xSeries.length < 3) {
        res.status(400).json({ error: 'Spreadsheet requires at least 3 numeric rows in columns B and C.' });
        return;
      }

      const descX = computeDescriptiveStats(xSeries, 'Baseline (Col B)');
      const descY = computeDescriptiveStats(ySeries, 'Projected (Col C)');
      const ols = runMultipleOls(ySeries, [{ name: 'Baseline_ColB', values: xSeries }]);
      const sumX = xSeries.reduce((a, b) => a + b, 0);
      const sumY = ySeries.reduce((a, b) => a + b, 0);
      const growthPct = sumX !== 0 ? ((sumY - sumX) / sumX) * 100 : 0;

      const metricsSummary = `n=${ols.n} segments | Aggregate Col B=${sumX.toFixed(1)} -> Col C=${sumY.toFixed(1)} (${growthPct >= 0 ? '+' : ''}${growthPct.toFixed(2)}%) | OLS slope=${ols.coefficients[1]?.estimate.toFixed(4)} (HC1 SE=${ols.coefficients[1]?.robustStdError.toFixed(4)}, R²=${ols.rSquared.toFixed(4)}, F=${ols.fStat.toFixed(2)})`;
      steps.push({
        step: '2. Deterministic Formula & OLS Validation',
        detail: metricsSummary,
        ms: Number((performance.now() - t2).toFixed(2)),
      });

      // Step 3: Narrative Synthesis (Offline Deterministic OR Cloud Gemini Hybrid)
      const t3 = performance.now();
      const pipelineTopic = topic?.trim() || `${sheetDoc.title} — Research-to-Decision Executive Synthesis`;
      const citationList = refs.map((r) => `[${r.citationKey}] ${r.authors} (${r.year}). ${r.title}`).join('; ');
      let executiveTakeaway = `Deterministic econometric evaluation across ${ols.n} segments confirms aggregate expansion from ${sumX.toFixed(1)} to ${sumY.toFixed(1)} (${growthPct >= 0 ? '+' : ''}${growthPct.toFixed(2)}%), with OLS slope β₁=${ols.coefficients[1]?.estimate.toFixed(3)} (White HC1 p=${ols.coefficients[1]?.robustPValue.toFixed(4)}, R²=${ols.rSquared.toFixed(4)}). Findings align with empirical enterprise productivity evidence [${refs[0]?.citationKey || 'Workspace'}] and variance estimation standards [${refs[1]?.citationKey || 'White1980'}].`;

      if (!useOffline) {
        try {
          const aiRes = await runAiAssistantChat({
            prompt: `Write a crisp 2-sentence executive decision takeaway grounded strictly in these exact computed numbers (do NOT modify any number): ${metricsSummary}. Citations available: ${citationList}. Topic: ${pipelineTopic}`,
            mode: 'datascience',
            thinkingDepth: 'low',
            offlineOnly: false,
            activeDocTitle: sheetDoc.title,
            activeDocType: 'xlsx',
            activeDocContext: metricsSummary,
          });
          if (aiRes.reply?.trim()) {
            executiveTakeaway = aiRes.reply.trim();
          }
        } catch {
          // Gracefully retain deterministic takeaway if cloud call errors
        }
      }
      steps.push({
        step: useOffline ? '3. Offline Grounded Synthesis' : '3. Cloud Gemini Hybrid Synthesis',
        detail: useOffline
          ? 'Generated strictly grounded narrative with zero external network calls.'
          : 'Synthesized executive narrative constrained to deterministic OLS invariants.',
        ms: Number((performance.now() - t3).toFixed(2)),
      });

      // Step 4: Generate Cross-Linked Word Report, Editable Slide Deck & Brief
      const t4 = performance.now();
      const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ');
      const reportHtml = `<h1>${pipelineTopic}</h1>
<p><strong>Generated via Flagship Pipeline:</strong> ${stamp} UTC · <strong>Mode:</strong> ${useOffline ? 'Local Offline Deterministic' : 'Cloud Gemini Hybrid'}</p>
<h2>1. Executive Decision Summary</h2>
<p>${executiveTakeaway}</p>
<h2>2. Verified Quantitative &amp; Econometric Diagnostics</h2>
<p>Source Workbook: <em>${sheetDoc.title}</em> (${ols.n} matched segments). Aggregate baseline: ${sumX.toFixed(2)}; aggregate projected: ${sumY.toFixed(2)} (${growthPct >= 0 ? '+' : ''}${growthPct.toFixed(2)}%).</p>
<table>
  <thead>
    <tr><th>Term</th><th>Estimate</th><th>Std. Error</th><th>HC1 Robust SE</th><th>Robust p-value</th></tr>
  </thead>
  <tbody>
    ${ols.coefficients
      .map(
        (c) =>
          `<tr><td>${c.name}</td><td>${c.estimate.toFixed(4)}</td><td>${c.stdError.toFixed(4)}</td><td>${c.robustStdError.toFixed(4)}</td><td>${c.robustPValue.toFixed(4)}</td></tr>`
      )
      .join('')}
  </tbody>
</table>
<p>Model Fit: R² = ${ols.rSquared.toFixed(4)}, Adjusted R² = ${ols.adjRSquared.toFixed(4)}, Durbin-Watson = ${ols.durbinWatson.toFixed(3)}, Breusch-Pagan p = ${ols.breuschPaganP.toFixed(4)}. Mean Projected Value = ${descY.mean.toFixed(2)} (SD = ${descY.stdDev.toFixed(2)}; Baseline Mean = ${descX.mean.toFixed(2)}).</p>
<h2>3. Grounded Bibliographic References</h2>
<ul>
  ${refs.map((r) => `<li><strong>[${r.citationKey}]</strong> ${r.authors} (${r.year}). <em>${r.title}</em>. ${r.journal}${r.doi ? ` · DOI: ${r.doi}` : ''}</li>`).join('')}
</ul>`;

      const createdDocx = createDocument({
        title: `Decision Report — ${sheetDoc.title}`,
        type: 'docx',
        folder: 'Innovation Lab',
        content: {
          headerText: 'SmartOffice+ · Verifiable Decision Report',
          footerText: `Provenance Verified · ${useOffline ? 'Offline Engine' : 'Hybrid Engine'}`,
          showPageNumbers: true,
          margins: 'normal',
          direction: 'ltr',
          html: reportHtml,
        },
      });

      const createdPptx = createDocument({
        title: `Executive Brief Deck — ${sheetDoc.title}`,
        type: 'pptx',
        folder: 'Innovation Lab',
        content: {
          theme: 'cobalt',
          direction: 'ltr',
          slides: [
            {
              id: `fs-1-${Date.now()}`,
              layout: 'title',
              title: pipelineTopic,
              subtitle: `Verifiable Research-to-Decision Briefing · ${stamp} UTC`,
              notes: `Generated automatically from ${sheetDoc.title} with deterministic OLS verification.`,
            },
            {
              id: `fs-2-${Date.now()}`,
              layout: 'bullets',
              title: 'Verified Quantitative Findings',
              bullets: [
                `Aggregate shift: ${sumX.toFixed(1)} -> ${sumY.toFixed(1)} (${growthPct >= 0 ? '+' : ''}${growthPct.toFixed(2)}%)`,
                `OLS Slope (Col C on Col B): β₁ = ${ols.coefficients[1]?.estimate.toFixed(4)} (R² = ${ols.rSquared.toFixed(4)})`,
                `White HC1 Robust SE: ${ols.coefficients[1]?.robustStdError.toFixed(4)} (p = ${ols.coefficients[1]?.robustPValue.toFixed(4)})`,
                `Cited basis: ${refs.map((r) => `[${r.citationKey}]`).join(', ') || 'Workspace Data'}`,
              ],
              notes: executiveTakeaway,
            },
            {
              id: `fs-3-${Date.now()}`,
              layout: 'chart',
              title: `${sheetDoc.title}: Segment Projection`,
              chartData: {
                title: 'Projected Segment Values',
                seriesName: 'Projected',
                chartType: 'column',
                labels: labels.slice(0, 8),
                values: ySeries.slice(0, 8),
              },
              notes: 'Chart populated directly from verified spreadsheet evaluation.',
            },
            {
              id: `fs-4-${Date.now()}`,
              layout: 'quote',
              title: 'Executive Decision Takeaway',
              quote: executiveTakeaway,
              author: `SmartOffice+ Provenance Engine (${useOffline ? 'Offline' : 'Cloud Hybrid'})`,
              notes: 'Review provenance ledger entry in Intelligence & Lab view.',
            },
          ],
        },
      });

      const createdMd = createDocument({
        title: `Provenance Brief — ${sheetDoc.title}.md`,
        type: 'md',
        folder: 'Innovation Lab',
        content: {
          mode: 'markdown',
          source: `# ${pipelineTopic}\n\n- **Source Workbook:** \`${sheetDoc.title}\` (\`${sheetDoc.id}\`)\n- **Execution Mode:** ${useOffline ? 'Offline Deterministic Engine' : 'Cloud Gemini Hybrid'}\n- **Deterministic Metrics:** ${metricsSummary}\n\n## Executive Takeaway\n\n${executiveTakeaway}\n\n## Linked Citations\n\n${refs.map((r) => `- **[${r.citationKey}]** ${r.authors} (${r.year}). *${r.title}*`).join('\n')}\n`,
        },
      });

      steps.push({
        step: '4. Cross-Document Artifact Synthesis',
        detail: `Created Word Report, Editable Slide Deck, and Provenance Brief in SQLite workspace.`,
        ms: Number((performance.now() - t4).toFixed(2)),
      });

      // Step 5: Record Provenance Ledger Lineage
      const t5 = performance.now();
      const sourceRef = [sheetDoc.id, ...refs.map((r) => r.citationKey), ...textReports.map((d) => d.id)].join(', ');
      const provReport = recordProvenance({
        sourceType: 'flagship_pipeline',
        sourceRef,
        targetDocId: createdDocx.id,
        calculationSummary: metricsSummary,
        modelUsed: useOffline ? 'offline-deterministic-engine' : 'gemini-4-hydrogen + ols-solver',
        confidenceNote: 'Exact OLS & formula calculation verified before document creation',
        offlineMode: useOffline,
      });
      recordProvenance({
        sourceType: 'flagship_pipeline',
        sourceRef: `${sheetDoc.id}, ${createdDocx.id}`,
        targetDocId: createdPptx.id,
        calculationSummary: `4-slide deck synthesized from ${createdDocx.title} & ${sheetDoc.title}`,
        modelUsed: useOffline ? 'offline-deterministic-engine' : 'gemini-4-hydrogen + ols-solver',
        confidenceNote: 'Chart values bound directly to evaluated workbook cells',
        offlineMode: useOffline,
      });
      steps.push({
        step: '5. Provenance & Intelligence Graph Indexing',
        detail: `Recorded verifiable lineage #${provReport.id} linking sources to ${createdDocx.id} and ${createdPptx.id}.`,
        ms: Number((performance.now() - t5).toFixed(2)),
      });

      res.json({
        status: 'completed',
        offlineMode: useOffline,
        durationMs: Number((performance.now() - started).toFixed(2)),
        metricsSummary,
        steps,
        createdDocs: [
          { id: createdDocx.id, title: createdDocx.title, type: 'docx' },
          { id: createdPptx.id, title: createdPptx.title, type: 'pptx' },
          { id: createdMd.id, title: createdMd.title, type: 'md' },
        ],
        provenanceId: provReport.id,
      });
    } catch (err: unknown) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Flagship pipeline execution failed' });
    }
  });

  app.get('/api/innovation/contradictions', (_req, res) => {
    res.json({ alerts: detectWorkspaceContradictions() });
  });

  // ---------- National Development Intelligence Lab & Spatial GIS API ----------
  app.get('/api/devlab/regions', (_req, res) => {
    const regions = listRegionalIndicators();
    const geojson = {
      type: 'FeatureCollection',
      features: regions.map((r) => ({
        type: 'Feature',
        properties: {
          id: r.id,
          regionCode: r.regionCode,
          regionName: r.regionName,
          corridor: r.corridor,
          gdpGrowthPct: r.gdpGrowthPct,
          unemploymentPct: r.unemploymentPct,
          inflationPct: r.inflationPct,
          publicInvestmentM: r.publicInvestmentM,
          digitalIndex: r.digitalIndex,
          populationM: r.populationM,
        },
        geometry: {
          type: 'Point',
          coordinates: [r.lon, r.lat],
        },
      })),
    };
    res.json({ regions, geojson });
  });

  app.post('/api/devlab/regions', (req, res) => {
    const body = req.body as Partial<RegionalDevIndicator>;
    if (!body.regionCode?.trim() || !body.regionName?.trim()) {
      res.status(400).json({ error: 'regionCode and regionName are required' });
      return;
    }
    const saved = upsertRegionalIndicator({
      id: body.id,
      regionCode: body.regionCode.trim(),
      regionName: body.regionName.trim(),
      corridor: body.corridor || 'North',
      gdpGrowthPct: Number(body.gdpGrowthPct ?? 3.5),
      unemploymentPct: Number(body.unemploymentPct ?? 11.0),
      inflationPct: Number(body.inflationPct ?? 4.0),
      publicInvestmentM: Number(body.publicInvestmentM ?? 1000),
      digitalIndex: Number(body.digitalIndex ?? 60),
      populationM: Number(body.populationM ?? 1.0),
      lat: body.lat,
      lon: body.lon,
      mapX: body.mapX,
      mapY: body.mapY,
    });
    res.status(201).json({ region: saved });
  });

  app.delete('/api/devlab/regions/:id', (req, res) => {
    const deleted = deleteRegionalIndicator(req.params.id);
    if (!deleted) {
      res.status(404).json({ error: 'Region not found' });
      return;
    }
    res.json({ deleted: true });
  });

  app.post('/api/devlab/simulate', (req, res) => {
    const input = req.body as Partial<PolicySimulationInput>;
    const regions = listRegionalIndicators();
    const sim = simulateNationalPolicy(regions, {
      investmentDeltaPct: Number(input.investmentDeltaPct ?? 10),
      taxRateDeltaPct: Number(input.taxRateDeltaPct ?? 0),
      digitalSpendDeltaPct: Number(input.digitalSpendDeltaPct ?? 15),
      horizonYears: Number(input.horizonYears ?? 5),
    });

    // Deterministic cross-regional OLS: GDP growth ~ Digital Index + Investment per capita
    const y = regions.map((r) => r.gdpGrowthPct);
    const xDigital = regions.map((r) => r.digitalIndex);
    const xInvPerCap = regions.map((r) => r.publicInvestmentM / Math.max(r.populationM, 0.25));
    let olsSummary = null;
    if (regions.length >= 4) {
      try {
        const ols = runMultipleOls(y, [
          { name: 'DigitalIndex', values: xDigital },
          { name: 'InvPerCapita', values: xInvPerCap },
        ]);
        olsSummary = {
          rSquared: Number(ols.rSquared.toFixed(4)),
          adjRSquared: Number(ols.adjRSquared.toFixed(4)),
          fStat: Number(ols.fStat.toFixed(3)),
          coefficients: ols.coefficients.map((c) => ({
            name: c.name,
            estimate: Number(c.estimate.toFixed(4)),
            robustPValue: Number(c.robustPValue.toFixed(4)),
          })),
        };
      } catch {
        olsSummary = null;
      }
    }

    res.json({ simulation: sim, olsSummary });
  });

  app.post('/api/devlab/deliverables', (req, res) => {
    const input = req.body as Partial<PolicySimulationInput> & { title?: string };
    const regions = listRegionalIndicators();
    const sim = simulateNationalPolicy(regions, {
      investmentDeltaPct: Number(input.investmentDeltaPct ?? 10),
      taxRateDeltaPct: Number(input.taxRateDeltaPct ?? 0),
      digitalSpendDeltaPct: Number(input.digitalSpendDeltaPct ?? 15),
      horizonYears: Number(input.horizonYears ?? 5),
    });

    const reportTitle = input.title?.trim() || 'National Development Policy Simulation Report';
    const html = `<h1>${reportTitle}</h1>
<p><strong>Policy Scenario Levers:</strong> Public Investment Δ ${sim.inputs.investmentDeltaPct}%, Tax Burden Δ ${sim.inputs.taxRateDeltaPct}%, Digital Capital Δ ${sim.inputs.digitalSpendDeltaPct}% (${sim.inputs.horizonYears}-Year Horizon)</p>
<h2>1. National Macroeconomic Outcomes (Simulated)</h2>
<p>Simulated Mean Regional Growth: <strong>${sim.nationalAvgGrowth}%</strong> · Spatial Gap Dispersion (SD): <strong>${sim.nationalGapStdDev} pts</strong>.</p>
<table>
  <thead><tr><th>Region</th><th>Corridor</th><th>Dev Score</th><th>Gap to Leading</th><th>Simulated Growth</th><th>Proj. Unemployment</th></tr></thead>
  <tbody>
    ${sim.regionalSummary
      .map(
        (r) =>
          `<tr><td>${r.regionName}</td><td>${r.corridor}</td><td>${r.baseScore}</td><td>${r.gapToLeading} pts</td><td>${r.simulatedGrowthPct}%</td><td>${r.projectedUnemploymentPct}%</td></tr>`
      )
      .join('')}
  </tbody>
</table>
<h2>2. Structural Equations &amp; Calibrated Multipliers</h2>
<ul>${sim.equations.map((eq) => `<li><code>${eq}</code></li>`).join('')}</ul>
<h2>3. Explicit Assumptions &amp; Analytical Limitations</h2>
<ul>${[...sim.assumptions, ...sim.limitations].map((l) => `<li>${l}</li>`).join('')}</ul>`;

    const createdDocx = createDocument({
      title: reportTitle,
      type: 'docx',
      folder: 'National Dev Lab',
      content: {
        headerText: 'SmartOffice+ · National Development Intelligence Lab',
        footerText: 'Policy Simulation (Includes Explicit Assumptions & Limitations)',
        showPageNumbers: true,
        margins: 'normal',
        direction: 'ltr',
        html,
      },
    });

    const createdPptx = createDocument({
      title: `${reportTitle} — Briefing Deck`,
      type: 'pptx',
      folder: 'National Dev Lab',
      content: {
        theme: 'emerald',
        direction: 'ltr',
        slides: [
          {
            id: `nd-1-${Date.now()}`,
            layout: 'title',
            title: reportTitle,
            subtitle: `Inv ${sim.inputs.investmentDeltaPct >= 0 ? '+' : ''}${sim.inputs.investmentDeltaPct}% · Tax ${sim.inputs.taxRateDeltaPct >= 0 ? '+' : ''}${sim.inputs.taxRateDeltaPct}% · Digital ${sim.inputs.digitalSpendDeltaPct >= 0 ? '+' : ''}${sim.inputs.digitalSpendDeltaPct}%`,
            notes: 'Highlight transparent calibration assumptions and regional convergence focus.',
          },
          {
            id: `nd-2-${Date.now()}`,
            layout: 'chart',
            title: 'Regional Composite Development Score (0–100)',
            chartData: {
              title: 'Composite Score by Region',
              seriesName: 'Dev Score',
              chartType: 'bar',
              labels: sim.regionalSummary.map((r) => r.regionName),
              values: sim.regionalSummary.map((r) => r.baseScore),
            },
            notes: 'Scores incorporate growth, employment, digitization, per-capita investment, and price stability.',
          },
          {
            id: `nd-3-${Date.now()}`,
            layout: 'table',
            title: 'Scenario Growth Trajectory (Optimistic / Baseline / Pessimistic)',
            tableData: [
              ['Year', 'Optimistic (%)', 'Baseline (%)', 'Pessimistic (%)', 'Proj. Unemp (%)'],
              ...sim.trajectory.map((t) => [
                String(t.year),
                `${t.optimisticGdp}%`,
                `${t.baselineGdp}%`,
                `${t.pessimisticGdp}%`,
                `${t.projectedUnemployment}%`,
              ]),
            ],
            notes: 'Decision-support simulation band; not a guaranteed forecast.',
          },
        ],
      },
    });

    const prov = recordProvenance({
      sourceType: 'econometrics',
      sourceRef: `national_dev_regions (${regions.length} regions)`,
      targetDocId: createdDocx.id,
      calculationSummary: `National simulation: Avg Growth=${sim.nationalAvgGrowth}%, Gap SD=${sim.nationalGapStdDev} pts (Inv=${sim.inputs.investmentDeltaPct}%, Tax=${sim.inputs.taxRateDeltaPct}%, Digital=${sim.inputs.digitalSpendDeltaPct}%)`,
      modelUsed: 'structural-policy-simulator',
      confidenceNote: 'Calibrated equations & limitations embedded verbatim in output deliverables',
      offlineMode: true,
    });

    res.status(201).json({
      simulation: sim,
      provenanceId: prov.id,
      createdDocs: [
        { id: createdDocx.id, title: createdDocx.title, type: 'docx' },
        { id: createdPptx.id, title: createdPptx.title, type: 'pptx' },
      ],
    });
  });



  // Model Context Protocol (MCP) JSON-RPC 2.0 Server Endpoint
  app.post('/api/mcp', (req, res) => {
    const { id, method, params } = req.body as {
      jsonrpc?: string;
      id?: string | number | null;
      method?: string;
      params?: Record<string, unknown>;
    };

    const mcpTools = [
      {
        name: 'list_documents',
        description: 'List documents in the SmartOffice+ local SQLite workspace.',
        inputSchema: { type: 'object', properties: { type: { type: 'string' } } },
      },
      {
        name: 'search_documents',
        description: 'Run SQLite FTS5 full-text search across all office files.',
        inputSchema: { type: 'object', properties: { query: { type: 'string' } }, required: ['query'] },
      },
      {
        name: 'read_document',
        description: 'Read structured text and metadata for a document by ID.',
        inputSchema: { type: 'object', properties: { id: { type: 'string' } }, required: ['id'] },
      },
      {
        name: 'create_document',
        description: 'Create a new DOCX, XLSX, PPTX, or Markdown document in the workspace.',
        inputSchema: {
          type: 'object',
          properties: {
            title: { type: 'string' },
            type: { type: 'string', enum: ['docx', 'xlsx', 'pptx', 'md'] },
            body: { type: 'string' },
          },
          required: ['title', 'type'],
        },
      },
    ];

    if (method === 'initialize') {
      res.json({
        jsonrpc: '2.0',
        id: id ?? null,
        result: {
          protocolVersion: '2024-11-05',
          serverInfo: { name: 'smartoffice-mcp', version: '1.0.0' },
          capabilities: { tools: {} },
        },
      });
      return;
    }

    if (method === 'tools/list') {
      res.json({ jsonrpc: '2.0', id: id ?? null, result: { tools: mcpTools } });
      return;
    }

    if (method === 'tools/call') {
      const toolName = String(params?.name || '');
      const args = (params?.arguments || {}) as Record<string, unknown>;

      if (toolName === 'list_documents') {
        const docs = listDocuments(typeof args.type === 'string' ? args.type : undefined);
        res.json({
          jsonrpc: '2.0',
          id: id ?? null,
          result: { content: [{ type: 'text', text: JSON.stringify(docs, null, 2) }] },
        });
        return;
      }

      if (toolName === 'search_documents') {
        const docs = searchDocumentsFts(String(args.query || ''));
        res.json({
          jsonrpc: '2.0',
          id: id ?? null,
          result: { content: [{ type: 'text', text: JSON.stringify(docs, null, 2) }] },
        });
        return;
      }

      if (toolName === 'read_document') {
        const doc = getDocumentById(String(args.id || ''));
        if (!doc) {
          res.json({ jsonrpc: '2.0', id: id ?? null, error: { code: -32602, message: 'Document not found' } });
          return;
        }
        res.json({
          jsonrpc: '2.0',
          id: id ?? null,
          result: {
            content: [
              {
                type: 'text',
                text: JSON.stringify({ id: doc.id, title: doc.title, type: doc.type, plainText: doc.plainText }, null, 2),
              },
            ],
          },
        });
        return;
      }

      if (toolName === 'create_document') {
        const type = (args.type as 'docx' | 'xlsx' | 'pptx' | 'md') || 'docx';
        const title = String(args.title || 'MCP Document');
        const body = String(args.body || '');
        const content =
          type === 'docx'
            ? {
                html: `<h1>${title}</h1><p>${body}</p>`,
                headerText: 'SmartOffice+',
                footerText: 'Generated via MCP',
                showPageNumbers: true,
                margins: 'normal' as const,
                direction: 'ltr' as const,
              }
            : type === 'md'
            ? { mode: 'markdown' as const, source: `# ${title}\n\n${body}` }
            : type === 'pptx'
            ? {
                theme: 'slate' as const,
                direction: 'ltr' as const,
                slides: [{ id: 's1', layout: 'title' as const, title, subtitle: body, notes: '' }],
              }
            : {
                activeSheetId: 'sheet-1',
                sheets: [{ id: 'sheet-1', name: 'Sheet1', cells: { A1: { raw: title, bold: true } }, conditionalRules: [] }],
              };

        const created = createDocument({ title, type, folder: 'MCP Imports', content });
        res.json({
          jsonrpc: '2.0',
          id: id ?? null,
          result: { content: [{ type: 'text', text: JSON.stringify({ id: created.id, title: created.title }) }] },
        });
        return;
      }

      res.json({ jsonrpc: '2.0', id: id ?? null, error: { code: -32601, message: `Unknown tool: ${toolName}` } });
      return;
    }

    res.json({ jsonrpc: '2.0', id: id ?? null, error: { code: -32601, message: 'Method not found' } });
  });

  const isProd = process.env.NODE_ENV === 'production';
  const distDir = path.resolve(process.cwd(), 'dist');

  if (!isProd) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else if (fs.existsSync(distDir)) {
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  const port = Number(process.env.PORT || 3000);
  app.listen(port, '0.0.0.0', () => {
    console.log(`SmartOffice+ running on http://0.0.0.0:${port}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
