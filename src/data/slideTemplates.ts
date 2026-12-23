import type {
  PptxContent,
  SlideChartType,
  SlideDesignTokens,
  SlideDiagramKind,
  SlideItem,
  SlideLayoutType,
} from '../types/office';

export interface SlidePresetDefinition {
  id: string;
  name: string;
  tagline: string;
  styleTag: 'Executive' | 'Technical' | 'Editorial' | 'Academic' | 'Spatial';
  paletteFamily: 'Navy' | 'Blue' | 'Gold' | 'Light' | 'Dark' | 'Emerald' | 'Violet';
  tokens: SlideDesignTokens;
}

export const SLIDE_PRESETS: SlidePresetDefinition[] = [
  {
    id: 'smartoffice-signature',
    name: 'SmartOffice Signature',
    tagline: 'Deep Navy, Electric Blue, Cyan & Premium Gold brand master',
    styleTag: 'Executive',
    paletteFamily: 'Navy',
    tokens: {
      id: 'smartoffice-signature',
      name: 'SmartOffice Signature',
      bgHex: '#07152F',
      surfaceHex: '#0F2347',
      fgHex: '#FFFFFF',
      subHex: '#B8D0F0',
      accentHex: '#1677FF',
      accentSecondaryHex: '#F5B942',
      borderHex: '#1E3A6E',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.02em',
      lineHeight: '1.45',
      cardRadius: 10,
      bgPattern: 'orbital',
      gradientCss: 'linear-gradient(135deg, #07152F 0%, #0C234B 55%, #121D4A 100%)',
    },
  },
  {
    id: 'midnight-technology',
    name: 'Midnight Technology',
    tagline: 'Obsidian slate with crisp electric cyan telemetry grids',
    styleTag: 'Technical',
    paletteFamily: 'Dark',
    tokens: {
      id: 'midnight-technology',
      name: 'Midnight Technology',
      bgHex: '#090D16',
      surfaceHex: '#111827',
      fgHex: '#F8FAFC',
      subHex: '#94A3B8',
      accentHex: '#16C8F4',
      accentSecondaryHex: '#773BFF',
      borderHex: '#1F2937',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.02em',
      lineHeight: '1.45',
      cardRadius: 8,
      bgPattern: 'grid',
      gradientCss: 'linear-gradient(135deg, #090D16 0%, #0F172A 100%)',
    },
  },
  {
    id: 'royal-blue-corporate',
    name: 'Royal Blue Corporate',
    tagline: 'Boardroom cobalt authority with structured white contrast',
    styleTag: 'Executive',
    paletteFamily: 'Blue',
    tokens: {
      id: 'royal-blue-corporate',
      name: 'Royal Blue Corporate',
      bgHex: '#0F295C',
      surfaceHex: '#163878',
      fgHex: '#FFFFFF',
      subHex: '#CBDDF7',
      accentHex: '#38BDF8',
      accentSecondaryHex: '#F5B942',
      borderHex: '#254C99',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.015em',
      lineHeight: '1.5',
      cardRadius: 8,
      bgPattern: 'dots',
      gradientCss: 'linear-gradient(145deg, #0F295C 0%, #173F8A 100%)',
    },
  },
  {
    id: 'black-gold-executive',
    name: 'Black and Gold Executive',
    tagline: 'High-contrast charcoal luxury accented with warm sovereign gold',
    styleTag: 'Executive',
    paletteFamily: 'Gold',
    tokens: {
      id: 'black-gold-executive',
      name: 'Black and Gold Executive',
      bgHex: '#0B0B0F',
      surfaceHex: '#16161D',
      fgHex: '#FAFAFA',
      subHex: '#A1A1AA',
      accentHex: '#F5B942',
      accentSecondaryHex: '#D97706',
      borderHex: '#27272F',
      isDark: true,
      headingFont: '"Source Serif 4", Georgia, serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.01em',
      lineHeight: '1.5',
      cardRadius: 6,
      bgPattern: 'none',
      gradientCss: 'linear-gradient(135deg, #0B0B0F 0%, #19171E 100%)',
    },
  },
  {
    id: 'academic-white',
    name: 'Academic White',
    tagline: 'Crisp scholarly paper canvas built for peer-reviewed citations',
    styleTag: 'Academic',
    paletteFamily: 'Light',
    tokens: {
      id: 'academic-white',
      name: 'Academic White',
      bgHex: '#FFFFFF',
      surfaceHex: '#F8FAFC',
      fgHex: '#0F172A',
      subHex: '#475569',
      accentHex: '#1D4ED8',
      accentSecondaryHex: '#0F766E',
      borderHex: '#E2E8F0',
      isDark: false,
      headingFont: '"Source Serif 4", Georgia, serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.015em',
      lineHeight: '1.55',
      cardRadius: 6,
      bgPattern: 'none',
    },
  },
  {
    id: 'scientific-blue',
    name: 'Scientific Blue',
    tagline: 'Clean lab notebook precision with icy structural gridlines',
    styleTag: 'Academic',
    paletteFamily: 'Blue',
    tokens: {
      id: 'scientific-blue',
      name: 'Scientific Blue',
      bgHex: '#F3F7FC',
      surfaceHex: '#FFFFFF',
      fgHex: '#0B1D39',
      subHex: '#475E80',
      accentHex: '#1677FF',
      accentSecondaryHex: '#0284C7',
      borderHex: '#D3E1F3',
      isDark: false,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.015em',
      lineHeight: '1.5',
      cardRadius: 8,
      bgPattern: 'grid',
    },
  },
  {
    id: 'modern-gradient',
    name: 'Modern Gradient',
    tagline: 'Rich royal violet to electric sapphire atmospheric depth',
    styleTag: 'Editorial',
    paletteFamily: 'Violet',
    tokens: {
      id: 'modern-gradient',
      name: 'Modern Gradient',
      bgHex: '#160E35',
      surfaceHex: '#23184E',
      fgHex: '#FFFFFF',
      subHex: '#D1C7F5',
      accentHex: '#16C8F4',
      accentSecondaryHex: '#A78BFA',
      borderHex: '#37286E',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '800',
      letterSpacing: '-0.025em',
      lineHeight: '1.42',
      cardRadius: 12,
      bgPattern: 'mesh',
      gradientCss: 'linear-gradient(135deg, #160E35 0%, #2B1768 55%, #0F2B63 100%)',
    },
  },
  {
    id: 'minimalist-editorial',
    name: 'Minimalist Editorial',
    tagline: 'Swiss gallery warm ivory with decisive editorial contrast',
    styleTag: 'Editorial',
    paletteFamily: 'Light',
    tokens: {
      id: 'minimalist-editorial',
      name: 'Minimalist Editorial',
      bgHex: '#FAF8F5',
      surfaceHex: '#FFFFFF',
      fgHex: '#171717',
      subHex: '#525252',
      accentHex: '#C2410C',
      accentSecondaryHex: '#0F172A',
      borderHex: '#E5E2DC',
      isDark: false,
      headingFont: '"Source Serif 4", Georgia, serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.02em',
      lineHeight: '1.5',
      cardRadius: 4,
      bgPattern: 'none',
    },
  },
  {
    id: 'economic-intelligence',
    name: 'Economic Intelligence',
    tagline: 'Policy & econometric clarity with tabular numeric rigor',
    styleTag: 'Executive',
    paletteFamily: 'Navy',
    tokens: {
      id: 'economic-intelligence',
      name: 'Economic Intelligence',
      bgHex: '#F7F9FC',
      surfaceHex: '#FFFFFF',
      fgHex: '#0D1B2A',
      subHex: '#415A77',
      accentHex: '#0F4C81',
      accentSecondaryHex: '#B45309',
      borderHex: '#D9E2EC',
      isDark: false,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.015em',
      lineHeight: '1.5',
      cardRadius: 6,
      bgPattern: 'dots',
    },
  },
  {
    id: 'gis-spatial-intelligence',
    name: 'GIS Spatial Intelligence',
    tagline: 'Topographic emerald & teal framing for regional GIS maps',
    styleTag: 'Spatial',
    paletteFamily: 'Emerald',
    tokens: {
      id: 'gis-spatial-intelligence',
      name: 'GIS Spatial Intelligence',
      bgHex: '#052924',
      surfaceHex: '#0A3B34',
      fgHex: '#ECFDF5',
      subHex: '#99F6E4',
      accentHex: '#2DD4BF',
      accentSecondaryHex: '#F5B942',
      borderHex: '#115E59',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.015em',
      lineHeight: '1.45',
      cardRadius: 8,
      bgPattern: 'grid',
      gradientCss: 'linear-gradient(135deg, #04201C 0%, #093932 100%)',
    },
  },
  {
    id: 'startup-innovation',
    name: 'Startup Innovation',
    tagline: 'Crisp high-velocity pitch deck geometry with electric highlights',
    styleTag: 'Technical',
    paletteFamily: 'Blue',
    tokens: {
      id: 'startup-innovation',
      name: 'Startup Innovation',
      bgHex: '#FFFFFF',
      surfaceHex: '#F1F5F9',
      fgHex: '#07152F',
      subHex: '#475569',
      accentHex: '#1677FF',
      accentSecondaryHex: '#773BFF',
      borderHex: '#CBD5E1',
      isDark: false,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '800',
      letterSpacing: '-0.025em',
      lineHeight: '1.42',
      cardRadius: 10,
      bgPattern: 'orbital',
    },
  },
  {
    id: 'luxury-business',
    name: 'Luxury Business',
    tagline: 'Muted warm stone & bronze editorial calm for private banking',
    styleTag: 'Executive',
    paletteFamily: 'Gold',
    tokens: {
      id: 'luxury-business',
      name: 'Luxury Business',
      bgHex: '#F4EFE6',
      surfaceHex: '#FBF9F5',
      fgHex: '#1F1B16',
      subHex: '#685E52',
      accentHex: '#9A6B2F',
      accentSecondaryHex: '#1F1B16',
      borderHex: '#DFD6C7',
      isDark: false,
      headingFont: '"Source Serif 4", Georgia, serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '600',
      letterSpacing: '-0.01em',
      lineHeight: '1.55',
      cardRadius: 4,
      bgPattern: 'none',
    },
  },
  {
    id: 'creative-studio',
    name: 'Creative Studio',
    tagline: 'Asymmetric Swiss clarity with vibrant coral & indigo accents',
    styleTag: 'Editorial',
    paletteFamily: 'Violet',
    tokens: {
      id: 'creative-studio',
      name: 'Creative Studio',
      bgHex: '#FFFDF9',
      surfaceHex: '#F5F3FF',
      fgHex: '#1E1B4B',
      subHex: '#4C1D95',
      accentHex: '#773BFF',
      accentSecondaryHex: '#EA580C',
      borderHex: '#DDD6FE',
      isDark: false,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '800',
      letterSpacing: '-0.025em',
      lineHeight: '1.45',
      cardRadius: 12,
      bgPattern: 'waves',
    },
  },
  {
    id: 'global-conference',
    name: 'Global Conference',
    tagline: 'Keynote stage legibility optimized for large auditorium screens',
    styleTag: 'Executive',
    paletteFamily: 'Navy',
    tokens: {
      id: 'global-conference',
      name: 'Global Conference',
      bgHex: '#0B132B',
      surfaceHex: '#1C2541',
      fgHex: '#FFFFFF',
      subHex: '#BCCCDC',
      accentHex: '#00B4D8',
      accentSecondaryHex: '#F5B942',
      borderHex: '#2B3A67',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '800',
      letterSpacing: '-0.02em',
      lineHeight: '1.42',
      cardRadius: 8,
      bgPattern: 'waves',
      gradientCss: 'linear-gradient(135deg, #0B132B 0%, #1C2541 100%)',
    },
  },
  {
    id: 'future-vision',
    name: 'Future Vision',
    tagline: 'Deep indigo-cyan orbital aesthetic for AI & frontier research',
    styleTag: 'Technical',
    paletteFamily: 'Violet',
    tokens: {
      id: 'future-vision',
      name: 'Future Vision',
      bgHex: '#060A18',
      surfaceHex: '#101730',
      fgHex: '#F8FAFC',
      subHex: '#A5B4FC',
      accentHex: '#16C8F4',
      accentSecondaryHex: '#F5B942',
      borderHex: '#1E2A52',
      isDark: true,
      headingFont: '"Plus Jakarta Sans", sans-serif',
      bodyFont: '"Plus Jakarta Sans", sans-serif',
      monoFont: '"JetBrains Mono", monospace',
      headingWeight: '700',
      letterSpacing: '-0.02em',
      lineHeight: '1.45',
      cardRadius: 10,
      bgPattern: 'orbital',
      gradientCss: 'linear-gradient(135deg, #060A18 0%, #111936 60%, #181340 100%)',
    },
  },
];

const LEGACY_THEME_MAP: Record<string, string> = {
  slate: 'midnight-technology',
  ivory: 'minimalist-editorial',
  cobalt: 'royal-blue-corporate',
  emerald: 'gis-spatial-intelligence',
  obsidian: 'black-gold-executive',
};

export function getPresetById(id?: string): SlidePresetDefinition {
  if (!id) return SLIDE_PRESETS[0];
  const mapped = LEGACY_THEME_MAP[id] || id;
  return SLIDE_PRESETS.find((p) => p.id === mapped) || SLIDE_PRESETS[0];
}

export function resolveSlideTokens(content: PptxContent, slide?: SlideItem): SlideDesignTokens {
  const basePreset = slide?.sectionThemePresetId
    ? getPresetById(slide.sectionThemePresetId)
    : getPresetById(content.presetId || content.theme);
  const base = content.designTokens && !slide?.sectionThemePresetId ? content.designTokens : basePreset.tokens;

  if (!content.brandKit) {
    return {
      ...base,
      accentHex: slide?.accentColorOverride || base.accentHex,
      bgPattern: slide?.backgroundPattern || base.bgPattern,
    };
  }

  return {
    ...base,
    bgHex: content.brandKit.bgHex || base.bgHex,
    fgHex: content.brandKit.fgHex || base.fgHex,
    accentHex: slide?.accentColorOverride || content.brandKit.primaryHex || base.accentHex,
    accentSecondaryHex: content.brandKit.accentHex || base.accentSecondaryHex,
    headingFont: content.brandKit.headingFont || base.headingFont,
    bodyFont: content.brandKit.bodyFont || base.bodyFont,
    bgPattern: slide?.backgroundPattern || base.bgPattern,
  };
}

export type TemplateCollectionId =
  | 'corporate'
  | 'tech'
  | 'academic'
  | 'economics'
  | 'editorial'
  | 'gis'
  | 'professional';

export interface SlideTemplateCatalogItem {
  id: string;
  name: string;
  collection: TemplateCollectionId;
  collectionLabel: string;
  industry: string;
  style: 'Executive' | 'Technical' | 'Editorial' | 'Academic' | 'Spatial';
  presetId: string;
  direction: 'ltr' | 'rtl';
  defaultChartType: SlideChartType;
  defaultDiagramKind: SlideDiagramKind;
  subtitle: string;
  tags: string[];
}

export const TEMPLATE_COLLECTIONS: Array<{ id: TemplateCollectionId; label: string; shortLabel: string }> = [
  { id: 'corporate', label: 'A. Corporate & Business', shortLabel: 'Corporate' },
  { id: 'tech', label: 'B. Technology & AI', shortLabel: 'Tech & AI' },
  { id: 'academic', label: 'C. Academic & Scientific', shortLabel: 'Academic' },
  { id: 'economics', label: 'D. Economics & Finance', shortLabel: 'Economics' },
  { id: 'editorial', label: 'E. Creative & Editorial', shortLabel: 'Editorial' },
  { id: 'gis', label: 'F. Geography & GIS', shortLabel: 'GIS & Maps' },
  { id: 'professional', label: 'G. Other Professional', shortLabel: 'Professional' },
];

function slug(s: string): string {
  return s.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/(^-|-$)/g, '');
}

const RAW_COLLECTION_SPECS: Array<{
  collection: TemplateCollectionId;
  collectionLabel: string;
  industry: string;
  items: Array<{
    name: string;
    presetId: string;
    style: SlideTemplateCatalogItem['style'];
    chart: SlideChartType;
    diagram: SlideDiagramKind;
    subtitle: string;
    rtl?: boolean;
  }>;
}> = [
  {
    collection: 'corporate',
    collectionLabel: 'A. Corporate and Business',
    industry: 'Corporate',
    items: [
      { name: 'Executive Premium', presetId: 'smartoffice-signature', style: 'Executive', chart: 'column', diagram: 'process', subtitle: 'Boardroom narrative & KPI dashboard master' },
      { name: 'Corporate Blue', presetId: 'royal-blue-corporate', style: 'Executive', chart: 'bar', diagram: 'orgchart', subtitle: 'Structured enterprise strategy & governance deck' },
      { name: 'Corporate Gold', presetId: 'black-gold-executive', style: 'Executive', chart: 'waterfall', diagram: 'timeline', subtitle: 'Shareholder briefing & EBITDA bridge system' },
      { name: 'Modern Business', presetId: 'startup-innovation', style: 'Executive', chart: 'area', diagram: 'flowchart', subtitle: 'Clean operating review & quarterly milestones' },
      { name: 'Annual Business Report', presetId: 'economic-intelligence', style: 'Executive', chart: 'column', diagram: 'timeline', subtitle: 'Full-year operational & audited summary' },
      { name: 'Strategic Planning', presetId: 'global-conference', style: 'Executive', chart: 'funnel', diagram: 'mindmap', subtitle: '3-year roadmap, horizon bets & resource allocation' },
      { name: 'Management Dashboard', presetId: 'midnight-technology', style: 'Technical', chart: 'kpi' as unknown as SlideChartType, diagram: 'process', subtitle: 'Weekly operational scorecard & SLA tracker' },
      { name: 'Business Performance', presetId: 'smartoffice-signature', style: 'Executive', chart: 'radar', diagram: 'flowchart', subtitle: 'Segment benchmarks & target variance analysis' },
      { name: 'Company Profile', presetId: 'luxury-business', style: 'Editorial', chart: 'doughnut', diagram: 'orgchart', subtitle: 'Capabilities overview, leadership & client footprint' },
      { name: 'Professional Consulting', presetId: 'academic-white', style: 'Executive', chart: 'waterfall', diagram: 'process', subtitle: 'Hypothesis-driven diagnostic & recommendation deck' },
    ],
  },
  {
    collection: 'tech',
    collectionLabel: 'B. Technology and Artificial Intelligence',
    industry: 'Technology',
    items: [
      { name: 'Futuristic AI', presetId: 'future-vision', style: 'Technical', chart: 'line', diagram: 'flowchart', subtitle: 'Autonomous multi-agent architecture & latency scale' },
      { name: 'Digital Transformation', presetId: 'smartoffice-signature', style: 'Technical', chart: 'bar', diagram: 'process', subtitle: 'Enterprise modernization & legacy workflow migration' },
      { name: 'Artificial Intelligence Research', presetId: 'scientific-blue', style: 'Academic', chart: 'scatter', diagram: 'mindmap', subtitle: 'Model evaluation benchmarks & ablation findings' },
      { name: 'Cybersecurity', presetId: 'midnight-technology', style: 'Technical', chart: 'heatmap', diagram: 'flowchart', subtitle: 'Zero-trust defense posture & incident response SLA' },
      { name: 'Cloud Computing', presetId: 'royal-blue-corporate', style: 'Technical', chart: 'area', diagram: 'orgchart', subtitle: 'Multi-region Kubernetes topology & FinOps savings' },
      { name: 'Software Engineering', presetId: 'midnight-technology', style: 'Technical', chart: 'histogram', diagram: 'flowchart', subtitle: 'DORA delivery metrics & microservices RFC' },
      { name: 'Data Science', presetId: 'modern-gradient', style: 'Technical', chart: 'boxplot', diagram: 'process', subtitle: 'Feature pipelines, variance diagnostics & uplift' },
      { name: 'Robotics and Automation', presetId: 'future-vision', style: 'Technical', chart: 'radar', diagram: 'process', subtitle: 'Autonomous actuator control & plant throughput' },
      { name: 'Smart Cities', presetId: 'gis-spatial-intelligence', style: 'Spatial', chart: 'geo', diagram: 'gis', subtitle: 'Urban telemetry grids & transit electrification' },
      { name: 'Innovation and Technology', presetId: 'startup-innovation', style: 'Technical', chart: 'bubble', diagram: 'timeline', subtitle: 'R&D portfolio horizon & commercialization velocity' },
    ],
  },
  {
    collection: 'academic',
    collectionLabel: 'C. Academic and Scientific',
    industry: 'Research & Education',
    items: [
      { name: 'University Research', presetId: 'academic-white', style: 'Academic', chart: 'scatter', diagram: 'process', subtitle: 'Faculty seminar & grant-ready study framework' },
      { name: 'Scientific Conference', presetId: 'scientific-blue', style: 'Academic', chart: 'boxplot', diagram: 'flowchart', subtitle: 'Keynote empirical paper & peer-review exhibits' },
      { name: 'PhD Defense', presetId: 'academic-white', style: 'Academic', chart: 'line', diagram: 'timeline', subtitle: 'Dissertation contribution, methodology & thesis defense' },
      { name: "Master's Thesis", presetId: 'scientific-blue', style: 'Academic', chart: 'bar', diagram: 'process', subtitle: 'Research questions, hypothesis tests & conclusions' },
      { name: 'Academic Lecture', presetId: 'minimalist-editorial', style: 'Academic', chart: 'column', diagram: 'mindmap', subtitle: 'Structured syllabus module & worked seminar examples' },
      { name: 'Research Methodology', presetId: 'economic-intelligence', style: 'Academic', chart: 'histogram', diagram: 'flowchart', subtitle: 'Sampling design, identification & robustness checks' },
      { name: 'Literature Review', presetId: 'academic-white', style: 'Academic', chart: 'timeline' as unknown as SlideChartType, diagram: 'mindmap', subtitle: 'Synthesis matrix, theoretical gaps & citations' },
      { name: 'Scientific Findings', presetId: 'scientific-blue', style: 'Academic', chart: 'heatmap', diagram: 'process', subtitle: 'Empirical observations, p-values & confidence intervals' },
      { name: 'Statistical Research', presetId: 'midnight-technology', style: 'Technical', chart: 'boxplot', diagram: 'flowchart', subtitle: 'Regression diagnostics, ANOVA & heteroskedasticity' },
      { name: 'International Conference', presetId: 'global-conference', style: 'Academic', chart: 'bubble', diagram: 'timeline', subtitle: 'Global symposium keynote & bilingual Arabic/English edition' },
    ],
  },
  {
    collection: 'economics',
    collectionLabel: 'D. Economics and Finance',
    industry: 'Finance & Policy',
    items: [
      { name: 'Macroeconomic Analysis', presetId: 'economic-intelligence', style: 'Executive', chart: 'line', diagram: 'flowchart', subtitle: 'GDP expansion, inflation trajectory & external balance' },
      { name: 'Microeconomic Analysis', presetId: 'academic-white', style: 'Academic', chart: 'scatter', diagram: 'process', subtitle: 'Price elasticity, market structure & consumer surplus' },
      { name: 'Econometrics', presetId: 'scientific-blue', style: 'Academic', chart: 'scatter', diagram: 'flowchart', subtitle: 'OLS, White HC1 SE, ARIMA(1,1,0) & Granger causality' },
      { name: 'Financial Analysis', presetId: 'black-gold-executive', style: 'Executive', chart: 'financial', diagram: 'process', subtitle: 'Free cash flow, ROIC decomposition & valuation range' },
      { name: 'Banking and Monetary Policy', presetId: 'royal-blue-corporate', style: 'Executive', chart: 'area', diagram: 'timeline', subtitle: 'Liquidity transmission, policy corridor & reserve ratios' },
      { name: 'Investment Analysis', presetId: 'luxury-business', style: 'Executive', chart: 'waterfall', diagram: 'process', subtitle: 'Capital allocation thesis, IRR sensitivity & exit multiples' },
      { name: 'Economic Forecasting', presetId: 'smartoffice-signature', style: 'Technical', chart: 'line', diagram: 'timeline', subtitle: 'Baseline, optimistic & downside scenario bands' },
      { name: 'Public Finance', presetId: 'economic-intelligence', style: 'Executive', chart: 'bar', diagram: 'orgchart', subtitle: 'Fiscal balance, sovereign capex & debt sustainability' },
      { name: 'Economic Development', presetId: 'gis-spatial-intelligence', style: 'Spatial', chart: 'geo', diagram: 'gis', subtitle: 'Regional convergence, industrial corridors & job creation' },
      { name: 'Business Intelligence', presetId: 'midnight-technology', style: 'Technical', chart: 'funnel', diagram: 'process', subtitle: 'Revenue cohorts, unit economics & margin telemetry' },
    ],
  },
  {
    collection: 'editorial',
    collectionLabel: 'E. Creative and Editorial',
    industry: 'Media & Design',
    items: [
      { name: 'Minimalist White', presetId: 'academic-white', style: 'Editorial', chart: 'line', diagram: 'timeline', subtitle: 'Whisper-quiet gallery layout with generous whitespace' },
      { name: 'Minimalist Black', presetId: 'black-gold-executive', style: 'Editorial', chart: 'bar', diagram: 'process', subtitle: 'Architectural obsidian frames & stark white display' },
      { name: 'Swiss Editorial', presetId: 'minimalist-editorial', style: 'Editorial', chart: 'column', diagram: 'timeline', subtitle: 'Precision asymmetric grid & numbered editorial cadence' },
      { name: 'Modern Typography', presetId: 'creative-studio', style: 'Editorial', chart: 'pie', diagram: 'mindmap', subtitle: 'Oversized statement typography & deliberate hierarchy' },
      { name: 'Geometric Abstract', presetId: 'smartoffice-signature', style: 'Editorial', chart: 'radar', diagram: 'mindmap', subtitle: 'Interlocking brand geometry & vibrant contrast blocks' },
      { name: 'Gradient Modern', presetId: 'modern-gradient', style: 'Editorial', chart: 'area', diagram: 'process', subtitle: 'Atmospheric royal violet & electric cyan transitions' },
      { name: 'Colorful Creative', presetId: 'creative-studio', style: 'Editorial', chart: 'doughnut', diagram: 'mindmap', subtitle: 'Expressive campaign storyboard & brand storytelling' },
      { name: 'Luxury Black and Gold', presetId: 'black-gold-executive', style: 'Executive', chart: 'financial', diagram: 'timeline', subtitle: 'Editorial serif headings with sovereign gold accents' },
      { name: 'Elegant Beige', presetId: 'luxury-business', style: 'Editorial', chart: 'bar', diagram: 'process', subtitle: 'Warm travertine canvas tailored for atelier portfolios' },
      { name: 'Magazine Style', presetId: 'minimalist-editorial', style: 'Editorial', chart: 'pie', diagram: 'timeline', subtitle: 'Spread-inspired pull quotes, photo grids & feature copy' },
    ],
  },
  {
    collection: 'gis',
    collectionLabel: 'F. Geography and GIS',
    industry: 'Geospatial & Planning',
    items: [
      { name: 'Geographic Intelligence', presetId: 'gis-spatial-intelligence', style: 'Spatial', chart: 'geo', diagram: 'gis', subtitle: 'Multi-corridor location analytics & coordinate layers' },
      { name: 'GIS Mapping', presetId: 'gis-spatial-intelligence', style: 'Spatial', chart: 'geo', diagram: 'gis', subtitle: 'Choropleth overlays, buffers & spatial clustering' },
      { name: 'Spatial Analysis', presetId: 'scientific-blue', style: 'Spatial', chart: 'scatter', diagram: 'gis', subtitle: 'Spatial autocorrelation & proximity index exhibits' },
      { name: 'Regional Development', presetId: 'economic-intelligence', style: 'Spatial', chart: 'bar', diagram: 'gis', subtitle: 'Territorial disparity reduction & infrastructure corridors' },
      { name: 'Environmental Analysis', presetId: 'gis-spatial-intelligence', style: 'Spatial', chart: 'heatmap', diagram: 'gis', subtitle: 'Watershed conservation, emissions & solar irradiance' },
      { name: 'Urban Planning', presetId: 'minimalist-editorial', style: 'Spatial', chart: 'doughnut', diagram: 'gis', subtitle: 'Transit-oriented zoning, density & civic amenities' },
      { name: 'Demographic Analysis', presetId: 'royal-blue-corporate', style: 'Spatial', chart: 'histogram', diagram: 'gis', subtitle: 'Age pyramids, migration corridors & workforce skill density' },
      { name: 'Satellite Imagery', presetId: 'midnight-technology', style: 'Spatial', chart: 'heatmap', diagram: 'gis', subtitle: 'Earth observation spectral indices & land-cover delta' },
      { name: 'Interactive Map Storytelling', presetId: 'future-vision', style: 'Spatial', chart: 'geo', diagram: 'timeline', subtitle: 'Chaptered spatial narrative across regional nodes' },
      { name: 'Geographic Business Intelligence', presetId: 'smartoffice-signature', style: 'Spatial', chart: 'geo', diagram: 'gis', subtitle: 'Site selection, logistics catchment & territory quotas' },
    ],
  },
  {
    collection: 'professional',
    collectionLabel: 'G. Other Professional Collections',
    industry: 'Cross-Industry',
    items: [
      { name: 'Investor Pitch Deck', presetId: 'startup-innovation', style: 'Executive', chart: 'waterfall', diagram: 'timeline', subtitle: 'Problem, traction, unit economics & Series A ask' },
      { name: 'Startup Presentation', presetId: 'modern-gradient', style: 'Technical', chart: 'area', diagram: 'process', subtitle: 'Product vision, GTM flywheels & team moat' },
      { name: 'Marketing Strategy', presetId: 'creative-studio', style: 'Editorial', chart: 'funnel', diagram: 'mindmap', subtitle: 'ICP positioning, channel attribution & campaign calendar' },
      { name: 'Product Launch', presetId: 'future-vision', style: 'Technical', chart: 'column', diagram: 'timeline', subtitle: 'Keynote reveal, customer story & launch readiness' },
      { name: 'Education and Training', presetId: 'academic-white', style: 'Academic', chart: 'bar', diagram: 'process', subtitle: 'Curriculum objectives, interactive drills & rubrics' },
      { name: 'Government Reports', presetId: 'royal-blue-corporate', style: 'Executive', chart: 'bar', diagram: 'orgchart', subtitle: 'Public policy audit, bilingual RTL support & KPIs' },
      { name: 'Project Management', presetId: 'economic-intelligence', style: 'Executive', chart: 'bar', diagram: 'timeline', subtitle: 'Critical path milestones, RAID log & sprint velocity' },
      { name: 'Healthcare', presetId: 'scientific-blue', style: 'Academic', chart: 'line', diagram: 'flowchart', subtitle: 'Clinical outcomes, triage throughput & patient safety' },
      { name: 'Environmental Sustainability', presetId: 'gis-spatial-intelligence', style: 'Spatial', chart: 'area', diagram: 'process', subtitle: 'Scope 1–3 decarbonization targets & ESG assurance' },
      { name: 'International Development', presetId: 'global-conference', style: 'Executive', chart: 'geo', diagram: 'gis', subtitle: 'SDG impact indicators, donor brief & multilingual edition' },
    ],
  },
];

export const SLIDE_TEMPLATE_CATALOG: SlideTemplateCatalogItem[] = RAW_COLLECTION_SPECS.flatMap((group) =>
  group.items.map((item) => ({
    id: `${group.collection}-${slug(item.name)}`,
    name: item.name,
    collection: group.collection,
    collectionLabel: group.collectionLabel,
    industry: group.industry,
    style: item.style,
    presetId: item.presetId,
    direction: 'ltr',
    defaultChartType: (['kpi', 'timeline'].includes(String(item.chart)) ? 'column' : item.chart) as SlideChartType,
    defaultDiagramKind: item.diagram,
    subtitle: item.subtitle,
    tags: [group.industry, item.style, item.name],
  }))
);

// Additional curated Arabic RTL Flagship Template entry helper
export function buildTemplateDeck(
  template: SlideTemplateCatalogItem,
  options?: { rtlArabic?: boolean }
): PptxContent {
  const preset = getPresetById(template.presetId);
  const isRtl = Boolean(options?.rtlArabic);
  const now = Date.now();

  const slides: SlideItem[] = isRtl
    ? [
        {
          id: `tpl-${now}-1`,
          layout: 'title',
          kicker: `${template.collectionLabel} · نسخة عربية احترافية`,
          title: `${template.name} — العرض الاستراتيجي المتكامل`,
          subtitle: 'تصميم احترافي ثنائي الاتجاه مع رسوم بيانية وجداول تفاعلية قابلة للتصدير إلى PowerPoint',
          transition: 'fade',
          animation: 'fadeIn',
          notes: 'الشريحة الافتتاحية: قدم السياق العام وأهداف العرض بإيجاز ووضوح.',
        },
        {
          id: `tpl-${now}-2`,
          layout: 'section',
          kicker: 'القسم الأول · الرؤية والمنهجية',
          title: 'التحول الذكي والحوكمة الرقمية',
          subtitle: 'ربط المؤشرات الكمية بالقرارات التنفيذية',
          transition: 'slide',
          notes: 'انتقل من التقديم العام إلى محاور التحليل الرئيسية.',
        },
        {
          id: `tpl-${now}-3`,
          layout: 'kpi',
          title: 'لوحة المؤشرات الرئيسية للأداء',
          subtitle: 'مقارنة الإنجاز الفعلي مقابل المستهدفات السنوية',
          kpis: [
            { label: 'مؤشر الكفاءة التشغيلية', value: '94.2%', delta: '+12.4%' },
            { label: 'نمو الإنتاجية السنوي', value: '+28.6%', delta: 'تجاوز الهدف' },
            { label: 'زمن إعداد التقارير', value: '18 دقيقة', delta: '-46% تحسن' },
            { label: 'معدل الاعتماد الرقمي', value: '82.5%', delta: '+19 نقطة' },
          ],
          notes: 'ركز على أثر الأتمتة في خفض زمن إعداد التقارير.',
        },
        {
          id: `tpl-${now}-4`,
          layout: 'chart',
          title: 'التطور الكمي عبر الفصول',
          subtitle: 'بيانات مرتبطة وقابلة للتحديث المباشر من Smart Sheets',
          chartData: {
            title: `${template.name} — الأداء الفصلي`,
            seriesName: 'المؤشر المرجعي',
            chartType: template.defaultChartType,
            labels: ['الربع ١', 'الربع ٢', 'الربع ٣', 'الربع ٤'],
            values: [42, 58, 71, 89],
            secondaryValues: [36, 48, 59, 73],
          },
          notes: 'وضح مسار النمو التصاعدي عبر الفصول الأربعة.',
        },
        {
          id: `tpl-${now}-5`,
          layout: 'split-image',
          title: 'الهيكلة والتدفق العملي',
          subtitle: 'مخطط ذكي قابل للتعديل بالكامل',
          bullets: [
            'توحيد مصادر البيانات في مستودع تحليلي آمن',
            'تطبيق معايير تدقيق الجودة الآلي قبل النشر',
            'تصدير مباشر متوافق مع PowerPoint و PDF',
          ],
          elements: [
            {
              id: `el-${now}-diag`,
              kind: 'diagram',
              diagramKind: template.defaultDiagramKind,
              x: 52,
              y: 26,
              w: 42,
              h: 58,
              fillColor: preset.tokens.accentHex,
              textColor: '#ffffff',
              diagramNodes: [
                { id: 'n1', label: 'جمع البيانات', sub: 'المصادر الأولية', color: '#1677FF' },
                { id: 'n2', label: 'التحليل الذكي', sub: 'النمذجة والاختبار', parentId: 'n1', color: '#773BFF' },
                { id: 'n3', label: 'صنع القرار', sub: 'التقرير التنفيذي', parentId: 'n2', color: '#059669' },
              ],
            },
          ],
          notes: 'اشرح المراحل الثلاث وكيفية ترابطها.',
        },
        {
          id: `tpl-${now}-6`,
          layout: 'closing',
          title: 'شكراً لحسن استماعكم',
          subtitle: 'SmartOffice+ · جودة، دقة، وتأثير مستدام',
          attribution: 'إدارة التحليل والابتكار',
          notes: 'افتح باب النقاش والأسئلة.',
        },
      ]
    : [
        {
          id: `tpl-${now}-1`,
          layout: 'title',
          kicker: `${template.collectionLabel} · ${template.industry}`,
          title: `${template.name}`,
          subtitle: `${template.subtitle} — Ready-to-edit executive design system`,
          transition: 'fade',
          animation: 'fadeIn',
          notes: `Open with the core strategic thesis for ${template.name} and establish audience context.`,
        },
        {
          id: `tpl-${now}-2`,
          layout: 'section',
          kicker: 'Section 01',
          title: 'Strategic Context & Core Narrative',
          subtitle: 'Connecting empirical signals to decisive priorities',
          transition: 'slide',
          notes: 'Transition slide setting the analytical frame for the rest of the deck.',
        },
        {
          id: `tpl-${now}-3`,
          layout: 'kpi',
          title: 'Executive Scorecard & Quantitative Benchmarks',
          subtitle: 'Live structured metrics aligned to target thresholds',
          kpis: [
            { label: 'Core Efficiency', value: '94.2%', delta: '+11.8% YoY' },
            { label: 'Cycle Reduction', value: '38%', delta: '-14 hrs/wk' },
            { label: 'Adoption Index', value: '81.4', delta: '+16.2 pts' },
            { label: 'Forecast Confidence', value: 'R² 0.91', delta: 'HC1 Verified' },
          ],
          notes: 'Walk stakeholders through the four headline numbers before diving into drivers.',
        },
        {
          id: `tpl-${now}-4`,
          layout: 'two-col',
          title: 'Comparative Positioning & Trade-Offs',
          subtitle: 'Baseline execution vs. accelerated target trajectory',
          bullets: [
            'Fragmented legacy manual slide authoring',
            'Static screenshots detached from source data',
            'Inconsistent typography across regional teams',
          ],
          rightBullets: [
            'Unified design tokens & reusable slide masters',
            'Live Excel-linked charts with instant recalculation',
            'Native multilingual RTL/LTR and OOXML portability',
          ],
          notes: 'Contrast the legacy baseline on the left with the target operating model on the right.',
        },
        {
          id: `tpl-${now}-5`,
          layout: 'chart',
          title: `${template.name} — Quantitative Progression`,
          subtitle: `Interactive ${template.defaultChartType.toUpperCase()} visualization · Click Edit Data to customize`,
          chartData: {
            title: `${template.name} Performance Trajectory`,
            seriesName: 'Target Model',
            chartType: template.defaultChartType,
            labels: ['Q1', 'Q2', 'Q3', 'Q4', 'Q1+1'],
            values: [38, 52, 64, 79, 92],
            secondaryValues: [32, 41, 49, 57, 65],
          },
          notes: 'Highlight inflection points and verify how spreadsheet updates propagate directly.',
        },
        {
          id: `tpl-${now}-6`,
          layout: template.collection === 'gis' ? 'map' : 'split-image',
          title:
            template.collection === 'gis'
              ? 'Regional Spatial Footprint & Priority Corridors'
              : 'Editable Architecture & Visual Diagram',
          subtitle: 'Every node, shape, and text box exports natively to PowerPoint',
          bullets: [
            'Automated ingestion from Word, PDF, and Excel sources',
            'Deterministic numeric validation before rendering charts',
            'Zero-compromise layout balance and WCAG contrast verification',
          ],
          elements: [
            {
              id: `el-${now}-diagram`,
              kind: 'diagram',
              diagramKind: template.defaultDiagramKind,
              x: 52,
              y: 25,
              w: 42,
              h: 60,
              fillColor: preset.tokens.accentHex,
              textColor: '#ffffff',
              diagramNodes: [
                { id: 'n1', label: 'North Corridor', sub: 'Baseline 78.4', metric: '78.4', color: '#1677FF' },
                { id: 'n2', label: 'East Hub', sub: 'Growth +6.2%', metric: '71.2', parentId: 'n1', color: '#16C8F4' },
                { id: 'n3', label: 'South Zone', sub: 'High Upside', metric: '63.9', parentId: 'n1', color: '#773BFF' },
              ],
            },
          ],
          notes: 'Explain the visual diagram structure and click any node in the editor to customize.',
        },
        {
          id: `tpl-${now}-7`,
          layout: 'timeline',
          title: 'Implementation Horizon & Delivery Milestones',
          subtitle: 'Phased governance from pilot validation to enterprise scale',
          bullets: [
            'Phase 1 (Weeks 1–4): Baseline audit, brand kit lock & source data binding',
            'Phase 2 (Weeks 5–10): Cross-team deployment, multilingual RTL localization',
            'Phase 3 (Weeks 11–16): Automated reporting pipelines & executive governance',
          ],
          notes: 'Confirm owners and delivery gates for each milestone.',
        },
        {
          id: `tpl-${now}-8`,
          layout: 'closing',
          title: 'Thank You · Questions & Next Steps',
          subtitle: `${template.name} · Built with SmartOffice+ Smart Slides`,
          attribution: 'Work Smarter. Create More. Achieve Greater.',
          notes: 'Invite executive Q&A and confirm action items.',
        },
      ];

  return {
    theme: preset.id,
    presetId: preset.id,
    designTokens: preset.tokens,
    direction: isRtl ? 'rtl' : template.direction,
    aspectRatio: '16:9',
    marginPx: 32,
    masterFooter: `SmartOffice+ · ${template.name}`,
    slides,
  };
}

// ============================================================================
// PRESENTATION ASSET LIBRARY (SECTION 12 — LICENSE TRACKED ORIGINAL SVG)
// ============================================================================

export interface SlideAssetItem {
  id: string;
  title: string;
  category:
    | 'Icons'
    | 'Illustrations'
    | 'Backgrounds'
    | 'Geometric'
    | 'GIS Maps'
    | 'Scientific'
    | 'Business'
    | 'Technology';
  license: string;
  attribution: string;
  kind: 'svg' | 'shape' | 'background';
  svgCode?: string;
  gradientBg?: string;
  tags: string[];
}

export const SLIDE_ASSET_LIBRARY: SlideAssetItem[] = [
  {
    id: 'asset-ai-brain',
    title: 'Neural Intelligence Mesh',
    category: 'Technology',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Vector Studio',
    kind: 'svg',
    tags: ['ai', 'neural', 'technology', 'nodes'],
    svgCode: `<svg viewBox="0 0 240 160" fill="none" xmlns="http://www.w3.org/2000/svg"><rect width="240" height="160" rx="14" fill="#07152F"/><circle cx="60" cy="80" r="18" fill="#1677FF" fill-opacity="0.25" stroke="#16C8F4" stroke-width="2"/><circle cx="120" cy="44" r="16" fill="#773BFF" fill-opacity="0.3" stroke="#A78BFA" stroke-width="2"/><circle cx="120" cy="116" r="16" fill="#1677FF" fill-opacity="0.3" stroke="#16C8F4" stroke-width="2"/><circle cx="182" cy="80" r="20" fill="#F5B942" fill-opacity="0.25" stroke="#F5B942" stroke-width="2"/><path d="M76 72 L105 50 M76 88 L105 110 M135 50 L164 70 M135 110 L164 90 M120 60 L120 100" stroke="#93C5FD" stroke-width="2" stroke-dasharray="4 3"/><circle cx="60" cy="80" r="5" fill="#16C8F4"/><circle cx="182" cy="80" r="6" fill="#F5B942"/></svg>`,
  },
  {
    id: 'asset-gis-corridor',
    title: 'Mediterranean GIS Corridor Map',
    category: 'GIS Maps',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Spatial Lab',
    kind: 'svg',
    tags: ['gis', 'map', 'geography', 'spatial', 'corridor'],
    svgCode: `<svg viewBox="0 0 240 160" fill="none" xmlns="http://www.w3.org/2000/svg"><rect width="240" height="160" rx="14" fill="#052924"/><path d="M18 46 Q78 28 134 44 T224 38 L224 134 L18 134 Z" fill="#0D4F45" stroke="#2DD4BF" stroke-width="1.5"/><path d="M35 88 Q95 70 150 92 T210 78" stroke="#F5B942" stroke-width="2.5" stroke-dasharray="5 4"/><circle cx="62" cy="82" r="7" fill="#2DD4BF"/><circle cx="122" cy="80" r="9" fill="#F5B942"/><circle cx="184" cy="84" r="7" fill="#16C8F4"/><text x="52" y="106" fill="#CCFBF1" font-size="10" font-family="sans-serif">West</text><text x="112" y="106" fill="#FEF3C7" font-size="10" font-family="sans-serif">Central</text><text x="174" y="106" fill="#CCFBF1" font-size="10" font-family="sans-serif">East</text></svg>`,
  },
  {
    id: 'asset-econ-growth',
    title: 'Macro Growth & Equity Curve',
    category: 'Business',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Vector Studio',
    kind: 'svg',
    tags: ['finance', 'growth', 'business', 'chart', 'arrow'],
    svgCode: `<svg viewBox="0 0 240 160" fill="none" xmlns="http://www.w3.org/2000/svg"><rect width="240" height="160" rx="14" fill="#0F172A"/><rect x="34" y="96" width="24" height="36" rx="4" fill="#1E3A8A"/><rect x="72" y="78" width="24" height="54" rx="4" fill="#1677FF"/><rect x="110" y="60" width="24" height="72" rx="4" fill="#16C8F4"/><rect x="148" y="40" width="24" height="92" rx="4" fill="#773BFF"/><rect x="186" y="24" width="24" height="108" rx="4" fill="#F5B942"/><path d="M36 86 L84 68 L122 50 L160 32 L198 18" stroke="#FFFFFF" stroke-width="2.5" stroke-linecap="round"/><circle cx="198" cy="18" r="5" fill="#F5B942"/></svg>`,
  },
  {
    id: 'asset-sci-helix',
    title: 'Scientific Vector Lattice',
    category: 'Scientific',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Science Kit',
    kind: 'svg',
    tags: ['science', 'research', 'academic', 'atom', 'data'],
    svgCode: `<svg viewBox="0 0 240 160" fill="none" xmlns="http://www.w3.org/2000/svg"><rect width="240" height="160" rx="14" fill="#F3F7FC"/><ellipse cx="120" cy="80" rx="74" ry="26" transform="rotate(-24 120 80)" stroke="#1677FF" stroke-width="2.5"/><ellipse cx="120" cy="80" rx="74" ry="26" transform="rotate(24 120 80)" stroke="#773BFF" stroke-width="2.5"/><ellipse cx="120" cy="80" rx="74" ry="26" transform="rotate(90 120 80)" stroke="#0284C7" stroke-width="2" stroke-dasharray="5 4"/><circle cx="120" cy="80" r="14" fill="#07152F"/><circle cx="120" cy="80" r="6" fill="#F5B942"/></svg>`,
  },
  {
    id: 'asset-geo-prism',
    title: 'Geometric Executive Prism',
    category: 'Geometric',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Vector Studio',
    kind: 'svg',
    tags: ['geometric', 'abstract', 'shape', 'triangle'],
    svgCode: `<svg viewBox="0 0 240 160" fill="none" xmlns="http://www.w3.org/2000/svg"><polygon points="120,16 206,136 34,136" fill="#1677FF" fill-opacity="0.22" stroke="#1677FF" stroke-width="2.5"/><polygon points="120,38 180,126 60,126" fill="#773BFF" fill-opacity="0.25" stroke="#773BFF" stroke-width="2"/><polygon points="120,64 152,114 88,114" fill="#F5B942" fill-opacity="0.7"/></svg>`,
  },
  {
    id: 'asset-collab-hub',
    title: 'Cross-Team Workflow Hub',
    category: 'Illustrations',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Vector Studio',
    kind: 'svg',
    tags: ['team', 'workflow', 'collaboration', 'people'],
    svgCode: `<svg viewBox="0 0 240 160" fill="none" xmlns="http://www.w3.org/2000/svg"><rect width="240" height="160" rx="14" fill="#FFFFFF" stroke="#E2E8F0"/><circle cx="70" cy="64" r="18" fill="#DBEAFE" stroke="#1677FF" stroke-width="2"/><circle cx="170" cy="64" r="18" fill="#EDE9FE" stroke="#773BFF" stroke-width="2"/><circle cx="120" cy="108" r="20" fill="#FEF3C7" stroke="#D97706" stroke-width="2"/><path d="M88 64 H152 M82 78 L106 96 M158 78 L134 96" stroke="#64748B" stroke-width="2" stroke-linecap="round"/></svg>`,
  },
  {
    id: 'asset-icon-shield',
    title: 'Zero-Trust Security Shield',
    category: 'Icons',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Icon System',
    kind: 'svg',
    tags: ['security', 'compliance', 'shield', 'trust'],
    svgCode: `<svg viewBox="0 0 120 120" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M60 12 L98 26 V58 C98 84 80 100 60 108 C40 100 22 84 22 58 V26 L60 12 Z" fill="#1677FF" fill-opacity="0.18" stroke="#1677FF" stroke-width="4"/><path d="M44 60 L55 71 L78 46" stroke="#16C8F4" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
  },
  {
    id: 'asset-icon-compass',
    title: 'Strategic Compass Mark',
    category: 'Icons',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Icon System',
    kind: 'svg',
    tags: ['strategy', 'compass', 'navigation', 'vision'],
    svgCode: `<svg viewBox="0 0 120 120" fill="none" xmlns="http://www.w3.org/2000/svg"><circle cx="60" cy="60" r="44" stroke="#F5B942" stroke-width="4" fill="#07152F" fill-opacity="0.12"/><polygon points="74,46 66,66 46,74 54,54" fill="#F5B942"/><circle cx="60" cy="60" r="5" fill="#FFFFFF"/></svg>`,
  },
  {
    id: 'asset-bg-navy-aurora',
    title: 'Deep Navy Orbital Aurora',
    category: 'Backgrounds',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Brand System',
    kind: 'background',
    tags: ['background', 'navy', 'gradient', 'aurora'],
    gradientBg: 'radial-gradient(circle at 80% 20%, rgba(22,200,244,0.28), transparent 45%), linear-gradient(135deg, #07152F 0%, #102A5C 55%, #231554 100%)',
  },
  {
    id: 'asset-bg-royal-sapphire',
    title: 'Royal Sapphire Executive Mesh',
    category: 'Backgrounds',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Brand System',
    kind: 'background',
    tags: ['background', 'blue', 'corporate', 'mesh'],
    gradientBg: 'radial-gradient(circle at 18% 82%, rgba(245,185,66,0.22), transparent 42%), linear-gradient(140deg, #0B1F4B 0%, #16408D 100%)',
  },
  {
    id: 'asset-bg-warm-editorial',
    title: 'Editorial Travertine Light',
    category: 'Backgrounds',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Brand System',
    kind: 'background',
    tags: ['background', 'light', 'editorial', 'beige'],
    gradientBg: 'linear-gradient(135deg, #FAF8F5 0%, #EFECE6 100%)',
  },
  {
    id: 'asset-bg-gis-topography',
    title: 'Emerald Topographic Depth',
    category: 'Backgrounds',
    license: 'SmartOffice+ Original Royalty-Free (CC0)',
    attribution: 'SmartOffice+ Brand System',
    kind: 'background',
    tags: ['background', 'gis', 'emerald', 'green'],
    gradientBg: 'radial-gradient(circle at 75% 25%, rgba(45,212,191,0.22), transparent 45%), linear-gradient(135deg, #04221E 0%, #0A3E36 100%)',
  },
];
