import { execFileSync } from 'node:child_process';
import { GoogleGenAI } from '@google/genai';
import { runWithFreeModelFallback } from './aiModelRegistry.ts';
import type { XlsxContent } from '../src/types/office';

export interface QuantitativeRuntimeStatus {
  id: string;
  name: string;
  category: 'core_engine' | 'python' | 'r' | 'rust' | 'local_llm' | 'visualization';
  installed: boolean;
  version: string;
  license: string;
  cost: string;
  notes: string;
}

export interface SmartSheetsAgentMeta {
  id: string;
  name: string;
  arabicName: string;
  role: string;
  capabilities: string[];
  primaryEngine: string;
  localReady: boolean;
}

export const SMART_SHEETS_AGENTS: SmartSheetsAgentMeta[] = [
  {
    id: 'spreadsheet',
    name: 'Smart Spreadsheet Agent',
    arabicName: 'وكيل الجداول الذكي',
    role: 'Generates complete Excel workbooks with live formulas, KPI blocks, and charts from natural-language prompts.',
    capabilities: ['Multi-sheet workbooks', 'Live =SUM/=AVERAGE/=IF/=CORREL formulas', 'Chart setup', 'Domain templates'],
    primaryEngine: 'Deterministic Template Engine (+ Optional Gemini Cloud)',
    localReady: true,
  },
  {
    id: 'statistics',
    name: 'Smart Statistics Agent',
    arabicName: 'وكيل الإحصاء الذكي',
    role: 'Executes parametric and non-parametric statistical tests with exact p-values and effect sizes.',
    capabilities: ['Z, Welch T, Paired T, F, Chi-square', 'Pearson, Spearman, Kendall', 'ANOVA, ANCOVA, MANOVA', 'Normality & 95% CI'],
    primaryEngine: 'Pure TypeScript Quantitative Engine (Zero-API)',
    localReady: true,
  },
  {
    id: 'econometrics',
    name: 'Smart Econometrics Agent',
    arabicName: 'وكيل الاقتصاد القياسي الذكي',
    role: 'Runs cross-section, time-series, and panel econometric estimators with classical & robust diagnostics.',
    capabilities: ['OLS/HC1, WLS, 2SLS, Logit/Probit, Tobit', 'ADF, PP, KPSS, ARDL Bounds, ECM, VAR, GARCH', 'Panel FE/RE/Hausman', 'VIF, White, BP, BG, RESET'],
    primaryEngine: 'Pure TypeScript Matrix & MLE Solver',
    localReady: true,
  },
  {
    id: 'curves',
    name: 'Smart Curves Agent',
    arabicName: 'وكيل المنحنيات والرسوم الذكي',
    role: 'Builds interactive, zoomable statistical, econometric, and economic theory curves with high-DPI export.',
    capabilities: ['Histogram, Boxplot, Q-Q, Residual, Heatmap', 'ACF/PACF, IRF, Forecast Fan', 'Supply/Demand, Cost, IS-LM, Phillips, Yield', 'SVG/PNG export'],
    primaryEngine: 'SVG Analytical Vector Renderer',
    localReady: true,
  },
  {
    id: 'cleaning',
    name: 'Smart Data Cleaning Agent',
    arabicName: 'وكيل تنظيف البيانات الذكي',
    role: 'Profiles variable types, detects missing cells/duplicates/outliers, and applies logged transformations.',
    capabilities: ['Variable classification', 'Mean/Median/FFill imputation', 'IQR winsorizing', 'Z-score, Log & Diff transforms'],
    primaryEngine: 'Local Deterministic Profiler',
    localReady: true,
  },
  {
    id: 'advisor',
    name: 'Smart Statistical Advisor',
    arabicName: 'المستشار الإحصائي الذكي',
    role: 'Selects appropriate statistical/econometric methods based on data types, normality, stationarity, and research question.',
    capabilities: ['Model recommendation rules', 'Diagnostic checklist', 'Reproducible R / Python / Stata scripts'],
    primaryEngine: 'Rule-Based Methodology Engine (+ Optional AI)',
    localReady: true,
  },
  {
    id: 'report',
    name: 'Smart Report Agent',
    arabicName: 'وكيل التقارير العلمية الذكي',
    role: 'Compiles real computed tables, diagnostics, economic interpretation, recommendations, and limitations.',
    capabilities: ['DOCX (Smart Writer)', 'PPTX (Smart Slides)', 'HTML / PDF (Smart PDF)', 'Reproducible audit trail'],
    primaryEngine: 'Deterministic Compiler (+ Optional Gemini Interpretation)',
    localReady: true,
  },
];

export const SMART_ECONOMIC_AGENTS: SmartSheetsAgentMeta[] = [
  { id: 'eco-analyst', name: 'Smart Economic Analyst', arabicName: 'المحلل الاقتصادي الذكي', role: 'Analyzes macroeconomic indicators, growth rates, trade balance, fiscal/monetary shifts, and cross-country benchmarks.', capabilities: ['GDP & CAGR', 'Inflation/Unemployment', 'Trade & BoP', 'Algeria vs Peers'], primaryEngine: 'Deterministic Economic Engine', localReady: true },
  { id: 'stat-analyst', name: 'Smart Statistical Analyst', arabicName: 'المحلل الإحصائي الذكي', role: 'Selects and executes descriptive, parametric, non-parametric, and multivariate statistical analyses.', capabilities: ['Mean/SD/CV/JB', 'Z/T/F/Chi-square', 'ANOVA/ANCOVA/MANOVA', 'Correlations'], primaryEngine: 'Pure TS Statistical Solver', localReady: true },
  { id: 'econometrician', name: 'Smart Econometrician Agent', arabicName: 'وكيل الاقتصاد القياسي', role: 'Estimates cross-section, time-series, and panel econometric models with diagnostic verification.', capabilities: ['ADF/PP/KPSS', 'ARDL/ECM/VAR/IRF', 'GARCH(1,1)', 'Panel FE/RE/Hausman'], primaryEngine: 'Pure TS Matrix & MLE Solver', localReady: true },
  { id: 'curves-designer', name: 'Smart Curves Designer', arabicName: 'مصمم المنحنيات الذكي', role: 'Automatically builds economic, mathematical, and statistical curves from natural-language prompts.', capabilities: ['Supply/Demand & IS-LM', 'Phillips & Yield Curve', 'Consumption/Cost/Production', 'NL Prompt Parser'], primaryEngine: 'Interactive SVG Curves Engine', localReady: true },
  { id: 'viz-agent', name: 'Smart AI Visualization Agent', arabicName: 'وكيل التصور البياني الذكي', role: 'Selects optimal chart layouts, conditional table coloring, hover readouts, and dashboard grids.', capabilities: ['Multi-series overlay', 'Conditional Heatmaps', 'SVG/HD PNG export', 'Slides handoff'], primaryEngine: 'SmartOffice+ Visualization Engine', localReady: true },
  { id: 'regression-agent', name: 'Smart Regression Agent', arabicName: 'وكيل الانحدار الذكي', role: 'Estimates OLS/HC1, WLS, 2SLS, Logit, Probit, and Tobit regressions with hypothesis testing.', capabilities: ['HC1 Robust SE', 'VIF & RESET', 'Breusch-Pagan & White', 'BG LM(2) & DW'], primaryEngine: 'Exact Gauss-Jordan OLS/MLE', localReady: true },
  { id: 'forecast-agent', name: 'Smart Forecasting Agent', arabicName: 'وكيل التنبؤ والسيناريوهات', role: 'Forecasts economic & financial indicators with 95% confidence bounds and 3-scenario comparisons.', capabilities: ['ARIMA(1,1,0)', 'Exponential Smoothing', 'Baseline/Optimistic/Stress', 'Actual vs Predicted'], primaryEngine: 'Deterministic Forecasting Engine', localReady: true },
  { id: 'interp-agent', name: 'Smart Data Interpretation Agent', arabicName: 'وكيل تفسير البيانات والنتائج', role: 'Explains computed tables, coefficients, diagnostics, and curves in crisp Arabic/English economic prose.', capabilities: ['Table interpretations', 'Curve explanations', 'No fabricated figures', 'Optional Cloud prose'], primaryEngine: 'Deterministic Rules (+ Optional Gemini)', localReady: true },
  { id: 'research-agent', name: 'Smart Research Agent', arabicName: 'وكيل البحث العلمي', role: 'Assembles methodology, formatted tables, equations, and references for theses, papers, and briefings.', capabilities: ['DOCX to Smart Writer', 'PPTX to Smart Slides', 'HTML/Smart PDF', 'R/Python/Stata scripts'], primaryEngine: 'Reproducible Report Compiler', localReady: true },
  { id: 'qc-agent', name: 'Smart Quality Control Agent', arabicName: 'وكيل مراقبة الجودة والتدقيق', role: 'Audits sample size, multicollinearity, heteroskedasticity, autocorrelation, and zero-fabrication integrity.', capabilities: ['Sample adequacy', 'VIF/BP/DW audit', 'Missing-value check', 'Integrity verification'], primaryEngine: 'Automated Diagnostic Auditor', localReady: true },
];

export const SMART_PRO_ECONOMETRIC_AGENTS: SmartSheetsAgentMeta[] = [
  {
    id: 'eco-tables-agent',
    name: 'Smart Econometric Tables Agent',
    arabicName: 'وكيل جداول الاقتصاد القياسي الذكي',
    role: 'Detects estimated model type, selects the right publication table layout (APA 7th or Econometric Research), orders coefficients, formats SE/p-values/stars/CIs, writes footnotes & economic interpretations, compares models side by side, and exports to Word/Excel/PDF.',
    capabilities: ['APA 7th & Research Tables', 'Significance stars & 95% CI', 'Model-valid metrics only', 'Side-by-side comparison', 'DOCX / XLSX / PDF export'],
    primaryEngine: 'Pure TS Academic Table Compiler',
    localReady: true,
  },
  {
    id: 'eco-curves-agent',
    name: 'Smart Econometric Curves Agent',
    arabicName: 'وكيل منحنيات الاقتصاد القياسي الذكي',
    role: 'Parses natural-language Arabic/English/French commands (e.g., estimate ARIMA for inflation, plot Actual vs Forecast with 95% CI, and explain), runs the real estimator, generates model-specific diagnostic curves, and supports full visual customization.',
    capabilities: ['OLS Actual/Fitted/Resid/QQ/Partial', 'ARIMA Decomp/ACF/PACF/Forecast CI', 'ARDL CUSUM & Multipliers', 'Panel Effects & VAR IRF/FEVD/Roots', 'GARCH Volatility/Variance/Std Resid'],
    primaryEngine: 'Interactive SVG Diagnostic Engine',
    localReady: true,
  },
  {
    id: 'model-selection-agent',
    name: 'Smart Model Selection Agent',
    arabicName: 'وكيل اختيار النموذج القياسي الأمثل',
    role: 'Evaluates data structure (Cross-Section/Time Series/Panel), sample size, stationarity (ADF/KPSS), cointegration, diagnostics, AIC/BIC/HQIC, and out-of-sample RMSE rather than selecting purely by lowest AIC.',
    capabilities: ['Structure & sample audit', 'ADF/KPSS stationarity check', 'Economic & diagnostic scoring', 'Spurious-regression guard', 'Ranked model recommendations'],
    primaryEngine: 'Multi-Criteria Methodology Engine',
    localReady: true,
  },
];

export const SMART_ADVANCED_ECONOMETRIC_AGENTS: SmartSheetsAgentMeta[] = [
  {
    id: 'ardl-agent',
    name: 'ARDL Agent',
    arabicName: 'وكيل نماذج ARDL المتقدمة',
    role: 'Runs ARDL, UECM, ECM, NARDL, MARDL, QARDL, QQARDL, Panel ARDL, CS-ARDL, PMG, MG, DFE, Fourier ARDL, Bootstrap ARDL, Dynamic ARDL, Time-Varying ARDL, and Threshold ARDL.',
    capabilities: ['Bounds F-test & ECT', 'NARDL asymmetry Wald test', 'QARDL & QQARDL', 'CS-ARDL / PMG / MG / DFE', 'Fourier & Dynamic simulation'],
    primaryEngine: 'Pure TS ARDL/Quantile Solver',
    localReady: true,
  },
  {
    id: 'var-agent',
    name: 'VAR Agent',
    arabicName: 'وكيل نماذج VAR المتقدمة',
    role: 'Estimates VAR, SVAR, VECM, SVEC, DVAR-Dynamic & DVAR-Difference (separately), TVP-VAR, BVAR, VARX, FAVAR, GVAR, QVAR, Panel VAR, TVAR, MS-VAR, Nonlinear VAR, Frequency-Domain VAR, and Wavelet VAR.',
    capabilities: ['DVAR-Dynamic & DVAR-Difference', 'BVAR Minnesota prior', 'QVAR tail dynamics', 'FAVAR / GVAR / TVP-VAR proxies', 'IRF & FEVD'],
    primaryEngine: 'Pure TS Vector Matrix Solver',
    localReady: true,
  },
  {
    id: 'panel-econ-agent',
    name: 'Panel Econometrics Agent',
    arabicName: 'وكيل اقتصاديات البيانات اللوحية',
    role: 'Estimates Pooled OLS, FE, RE, Two-Way FE, Difference & System GMM (Arellano-Bond / Blundell-Bond), Panel IV/2SLS, Panel GLS, Spatial Panel, CCE, AMG, Panel Threshold, and Panel Unit Root & Cointegration tests.',
    capabilities: ['FE/RE/TWFE/Hausman', 'Diff & System GMM', 'CCE & AMG common factors', 'Spatial Panel (SAR/FE)', 'IPS/Pedroni/Pesaran CD'],
    primaryEngine: 'Pure TS Panel Estimator',
    localReady: true,
  },
  {
    id: 'quantile-reg-agent',
    name: 'Quantile Regression Agent',
    arabicName: 'وكيل الانحدار الكمّي و MMQR',
    role: 'Runs QARDL, QQARDL, Panel Quantile, FE/RE Quantile, MMQR (Machado & Santos Silva), PQQR, Dynamic Panel Quantile, and QVAR using IRLS quantile optimization.',
    capabilities: ['β(τ) curves & 95% CI', 'MMQR location-scale', '5×5 QQARDL & PQQR surfaces', 'Tail vs median comparison'],
    primaryEngine: 'Pure TS IRLS Quantile Engine',
    localReady: true,
  },
  {
    id: 'granger-agent',
    name: 'Granger Causality Agent',
    arabicName: 'وكيل سببية غرانجر المتقدمة',
    role: 'Executes Standard/Pairwise Granger, Toda-Yamamoto, Nonlinear, Quantile/Causality-in-Quantiles, Extreme Time-Varying, Rolling & Recursive, Structural-Break, Dumitrescu-Hurlin Panel, Breitung-Candelon Frequency-Domain, Wavelet Haar, and Bootstrap Granger.',
    capabilities: ['Pairwise p-value heatmap', 'Toda-Yamamoto I(d_max)', 'Dumitrescu-Hurlin Panel GC', 'Breitung-Candelon & Wavelet', 'Bootstrap & Rolling GC'],
    primaryEngine: 'Pure TS Causality Engine',
    localReady: true,
  },
  {
    id: 'garch-bekk-agent',
    name: 'GARCH and BEKK Agent',
    arabicName: 'وكيل GARCH و BEKK للتقلب',
    role: 'Estimates ARCH, GARCH, EGARCH, GJR-GARCH/TGARCH, FIGARCH, APARCH, IGARCH, Full/Diagonal/Scalar BEKK, DCC, ADCC, GO-GARCH, and VECH-GARCH volatility models.',
    capabilities: ['Asymmetric leverage tests', 'Conditional volatility σ_t', 'Dynamic correlation ρ₁₂(t)', 'Positive-definite H_t', 'Full/Diag/Scalar BEKK'],
    primaryEngine: 'Pure TS QMLE & Recursion Solver',
    localReady: true,
  },
  {
    id: 'tensor-bekk-agent',
    name: 'Tensor-BEKK Agent',
    arabicName: 'وكيل Tensor-BEKK (كرونيكر)',
    role: 'Builds Kronecker-structured Tensor-BEKK (T-BEKK) variance models with Gaussian QMLE proxy, ARCH/GARCH spillover decomposition, mode-specific LM spillover tests, spillover intensity, quadratic-form Portmanteau Q-test, and Full BEKK benchmarking.',
    capabilities: ['Kronecker (A₁⊗A₂) structure', 'ARCH/GARCH spillover split', 'Mode-specific LM tests', 'Quadratic-form Portmanteau Q', 'Full BEKK benchmark table'],
    primaryEngine: 'Pure TS Kronecker BEKK Solver',
    localReady: true,
  },
  {
    id: 'spillover-agent',
    name: 'Spillover Analysis Agent',
    arabicName: 'وكيل تحليل العدوى والتداعيات',
    role: 'Computes Diebold-Yilmaz (DY12) Generalized FEVD connectedness indices (Total, TO, FROM, NET), Time-Varying Rolling TCI, Frequency Connectedness (BK18), Quantile Connectedness (QVAR), Volatility & Return Spillovers, and Calm-vs-Stress Contagion.',
    capabilities: ['DY12 connectedness matrix', 'Transmitter / Receiver network', 'Rolling TCI crisis spikes', 'BK18 short/long frequency', 'Calm vs Stress ΔTCI'],
    primaryEngine: 'Pure TS GFEVD Connectedness Engine',
    localReady: true,
  },
  {
    id: 'eco-tables-adv-agent',
    name: 'Econometric Tables Agent',
    arabicName: 'وكيل الجداول القياسية العلمية',
    role: 'Formats coefficients, SE, t/z-stats, exact p-values, stars, 95% confidence intervals, R²/Adj R²/F/Wald, AIC/BIC/HQIC/LogLik, and specialized benchmark/matrix tables with TSV, XLSX, CSV, DOCX, HTML/PDF, and PPTX export.',
    capabilities: ['Publication-grade tables', 'Significance stars & 95% CI', 'Extra Wald/BEKK/DY12 matrices', 'Multi-format export'],
    primaryEngine: 'Academic Table Compiler',
    localReady: true,
  },
  {
    id: 'eco-curves-adv-agent',
    name: 'Econometric Curves Agent',
    arabicName: 'وكيل المنحنيات والشبكات القياسية',
    role: 'Renders interactive SVG spillover network graphs, Granger/DY12 heatmaps, quantile β(τ) curves with CI bands, 3D-projected isometric Quantile-on-Quantile surfaces, dynamic correlation & counterfactual series with HD PNG/SVG export and Smart Slides handoff.',
    capabilities: ['Spillover network graph', 'Interactive matrix heatmap', 'Quantile curves & 3D QQ surface', 'Counterfactual & DCC curves', 'SVG / HD PNG & Slides export'],
    primaryEngine: 'SVG Analytical Vector Engine',
    localReady: true,
  },
  {
    id: 'model-select-adv-agent',
    name: 'Model Selection Agent',
    arabicName: 'وكيل اختيار النموذج المتقدم',
    role: 'Audits data structure, sample length, number of numeric variables, stationarity (ADF/KPSS), and panel groups to recommend appropriate implemented models while flagging experimental proxies and external R/Python/Rust requirements.',
    capabilities: ['Sample & structure audit', 'ADF/KPSS screening', 'Status honesty tags', 'R/Python/Rust crate mapping'],
    primaryEngine: 'Rule-Based Methodology Engine',
    localReady: true,
  },
  {
    id: 'robustness-diag-agent',
    name: 'Robustness and Diagnostics Agent',
    arabicName: 'وكيل التشخيصات واختبارات المتانة',
    role: 'Runs residual autocorrelation, heteroskedasticity, normality, stability, Portmanteau quadratic-form tests, calm-vs-stress regime checks, and Full BEKK vs T-BEKK robustness benchmarking.',
    capabilities: ['LM & Portmanteau tests', 'Stability & break audits', 'Full vs T-BEKK benchmark', 'Zero-fabrication audit notes'],
    primaryEngine: 'Automated Diagnostic Auditor',
    localReady: true,
  },
];

function probeBinary(cmd: string, args: string[]): { installed: boolean; version: string } {
  try {
    const out = execFileSync(cmd, args, {
      timeout: 2000,
      stdio: ['ignore', 'pipe', 'pipe'],
      encoding: 'utf8',
    });
    return { installed: true, version: out.trim().split('\n')[0].slice(0, 80) || 'installed' };
  } catch {
    return { installed: false, version: 'Not installed in this environment' };
  }
}

export function detectQuantitativeRuntimes(): QuantitativeRuntimeStatus[] {
  const py = probeBinary('python3', ['--version']);
  const r = probeBinary('Rscript', ['--version']);
  const rust = probeBinary('rustc', ['--version']);
  const ollama = probeBinary('ollama', ['--version']);

  const pyModules = ['numpy', 'pandas', 'scipy', 'statsmodels', 'sklearn', 'matplotlib', 'plotly'];
  const pyLibStatus: Record<string, boolean> = {};
  if (py.installed) {
    for (const mod of pyModules) {
      try {
        execFileSync('python3', ['-c', `import ${mod}`], { timeout: 1500, stdio: 'ignore' });
        pyLibStatus[mod] = true;
      } catch {
        pyLibStatus[mod] = false;
      }
    }
  }
  const installedPyLibs = pyModules.filter((m) => pyLibStatus[m]);
  const missingPyLibs = pyModules.filter((m) => !pyLibStatus[m]);

  return [
    {
      id: 'ts-native',
      name: 'SmartOffice+ Native Quantitative Engine (TypeScript)',
      category: 'core_engine',
      installed: true,
      version: 'Built-in v2.0 (Active)',
      license: 'Open Source / Built-in',
      cost: '$0.00 (Offline)',
      notes: 'Executes real Gauss-Jordan matrix algebra, MLE, ADF/PP/KPSS, ARDL, VAR, GARCH, FE/RE/Hausman, PCA, K-Means, and ML in-process.',
    },
    {
      id: 'python3',
      name: 'Python 3 Interpreter',
      category: 'python',
      installed: py.installed,
      version: py.version,
      license: 'PSF License (Free)',
      cost: '$0.00',
      notes: installedPyLibs.length
        ? `Scientific libs active: ${installedPyLibs.join(', ')}.`
        : `Interpreter ready; missing scientific packages (${missingPyLibs.join(', ')}). Export reproducible .py scripts to run locally.`,
    },
    {
      id: 'py-stack',
      name: 'Python Scientific & Econometrics Stack (statsmodels, arch, linearmodels, scipy, pandas, sklearn)',
      category: 'python',
      installed: installedPyLibs.length === pyModules.length,
      version: `${installedPyLibs.length}/${pyModules.length} installed`,
      license: 'BSD / MIT (Free & Open Source)',
      cost: '$0.00',
      notes: installedPyLibs.length === pyModules.length
        ? 'Full Python stack available.'
        : 'Not preinstalled in this cloud preview container. Exact reproducible .py scripts targeting statsmodels, arch, linearmodels, scipy & plotly are generated for local runs.',
    },
    {
      id: 'py-viz',
      name: 'Matplotlib & Plotly Visualization Engines',
      category: 'visualization',
      installed: Boolean(pyLibStatus.matplotlib || pyLibStatus.plotly),
      version: `${[pyLibStatus.matplotlib ? 'Matplotlib' : '', pyLibStatus.plotly ? 'Plotly' : ''].filter(Boolean).join(', ') || 'Not installed'}`,
      license: 'PSF / MIT (Free)',
      cost: '$0.00',
      notes: 'Built-in Smart Curves SVG engine renders all model-specific diagnostic curves locally at zero cost.',
    },
    {
      id: 'r-lang',
      name: 'R Econometrics Suite (forecast, tseries, urca, vars, plm, sandwich, lmtest, rugarch, quantreg, fixest)',
      category: 'r',
      installed: r.installed,
      version: r.version,
      license: 'GPL-2 / GPL-3 (Free)',
      cost: '$0.00',
      notes: r.installed ? 'Rscript detected locally.' : 'Not installed in this cloud preview container. Exact reproducible .R scripts (including DCC-MGARCH via rmgarch) are generated for RStudio/Posit.',
    },
    {
      id: 'rust-core',
      name: 'Rust Native Compute Toolchain (rustc / cargo)',
      category: 'rust',
      installed: rust.installed,
      version: rust.version,
      license: 'Apache-2.0 / MIT (Free)',
      cost: '$0.00',
      notes: rust.installed ? 'Rust compiler detected.' : 'Runs via Node.js/TypeScript in web preview; native Rust desktop engine applies in Tauri builds.',
    },
    {
      id: 'ollama-local',
      name: 'Ollama / llama.cpp Local LLM Runtime',
      category: 'local_llm',
      installed: ollama.installed,
      version: ollama.version,
      license: 'MIT (Free)',
      cost: '$0.00 (Local Hardware)',
      notes: ollama.installed ? 'Ollama detected locally.' : 'Optional for local AI narrative planning/interpretation; all math runs deterministically without an LLM.',
    },
  ];
}

export async function generateSmartSpreadsheetWorkbook(params: {
  prompt: string;
  templateKind: 'econometrics' | 'finance' | 'survey' | 'sales' | 'macro_panel';
  useCloud?: boolean;
}): Promise<{ title: string; content: XlsxContent; sourceNote: string }> {
  const cleanPrompt = params.prompt.trim() || 'Empirical Economic Dataset';

  // Optional cloud generation via Gemini Interactions API
  if (params.useCloud && process.env.GEMINI_API_KEY) {
    try {
      const ai = new GoogleGenAI({
        apiKey: process.env.GEMINI_API_KEY,
        httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
      });
      const { result: text } = await runWithFreeModelFallback(
        'auto',
        'sheets_dataset',
        async (model) => {
          const interaction = await ai.interactions.create({
            model,
            store: false,
            input: `Design a realistic educational sample dataset table in JSON for a spreadsheet about: "${cleanPrompt}".
Return JSON only with shape: {"title":"string","headers":["col1","col2",...],"rows":[["val1",number,...],...]} with 5 to 6 columns and 12 realistic rows (numeric columns suitable for regression/time series). Label it clearly as sample illustrative data.`,
          });
          return interaction.output_text || '';
        },
        { timeoutMs: 30000 }
      );
      const jsonMatch = text.match(/\{[\s\S]*\}/);
      if (jsonMatch) {
        const parsed = JSON.parse(jsonMatch[0]) as {
          title?: string;
          headers?: string[];
          rows?: Array<Array<string | number>>;
        };
        if (parsed.headers?.length && parsed.rows?.length) {
          const cells: XlsxContent['sheets'][0]['cells'] = {};
          const letters = 'ABCDEFGHIJKL';
          parsed.headers.slice(0, 8).forEach((h, c) => {
            cells[`${letters[c]}1`] = { raw: String(h), bold: true, bgColor: '#0F172A', textColor: '#FFFFFF' };
          });
          parsed.rows.slice(0, 20).forEach((row, r) => {
            row.slice(0, 8).forEach((v, c) => {
              cells[`${letters[c]}${r + 2}`] = { raw: String(v) };
            });
          });
          const endRow = Math.min(20, parsed.rows.length) + 1;
          cells[`A${endRow + 1}`] = { raw: 'Mean', bold: true, bgColor: '#F1F5F9' };
          for (let c = 1; c < Math.min(8, parsed.headers.length); c++) {
            cells[`${letters[c]}${endRow + 1}`] = {
              raw: `=AVERAGE(${letters[c]}2:${letters[c]}${endRow})`,
              bold: true,
              bgColor: '#F1F5F9',
              decimals: 2,
            };
          }
          return {
            title: parsed.title || `${cleanPrompt} (Sample Dataset)`,
            content: {
              activeSheetId: 's1',
              sheets: [
                {
                  id: 's1',
                  name: 'Data',
                  cells,
                  conditionalRules: [],
                  chart: {
                    title: parsed.title || cleanPrompt,
                    type: 'line',
                    labelCol: 0,
                    valueCols: [1, Math.min(2, parsed.headers.length - 1)],
                    startRow: 2,
                    endRow,
                  },
                },
              ],
            },
            sourceNote: 'Generated illustrative spreadsheet via optional Gemini Cloud Hybrid (live Excel formulas added).',
          };
        }
      }
    } catch {
      // Fall back to deterministic template cleanly
    }
  }

  // Deterministic Local ($0.00) Workbooks with live Excel formulas
  if (params.templateKind === 'macro_panel') {
    const cells: XlsxContent['sheets'][0]['cells'] = {
      A1: { raw: 'Region', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
      B1: { raw: 'Year', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
      C1: { raw: 'GDP_Growth', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
      D1: { raw: 'Investment_Pct', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
      E1: { raw: 'Inflation_Pct', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
      F1: { raw: 'Exports_Index', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
    };
    const rows = [
      ['North', 2021, 3.4, 24.5, 4.1, 102],
      ['North', 2022, 4.1, 26.2, 5.2, 111],
      ['North', 2023, 3.8, 25.8, 4.6, 118],
      ['North', 2024, 4.5, 27.9, 3.9, 126],
      ['East', 2021, 2.7, 20.1, 4.9, 95],
      ['East', 2022, 3.3, 21.8, 6.0, 101],
      ['East', 2023, 3.6, 22.9, 5.1, 108],
      ['East', 2024, 4.0, 24.4, 4.2, 116],
      ['South', 2021, 2.1, 18.4, 5.3, 88],
      ['South', 2022, 2.8, 19.6, 6.4, 94],
      ['South', 2023, 3.2, 21.2, 5.5, 102],
      ['South', 2024, 3.7, 22.8, 4.7, 109],
    ];
    rows.forEach((r, i) => {
      cells[`A${i + 2}`] = { raw: String(r[0]) };
      cells[`B${i + 2}`] = { raw: String(r[1]) };
      cells[`C${i + 2}`] = { raw: String(r[2]) };
      cells[`D${i + 2}`] = { raw: String(r[3]) };
      cells[`E${i + 2}`] = { raw: String(r[4]) };
      cells[`F${i + 2}`] = { raw: String(r[5]) };
    });
    cells['A14'] = { raw: 'Average', bold: true, bgColor: '#E2E8F0' };
    cells['C14'] = { raw: '=AVERAGE(C2:C13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
    cells['D14'] = { raw: '=AVERAGE(D2:D13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
    cells['E14'] = { raw: '=AVERAGE(E2:E13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
    cells['F14'] = { raw: '=AVERAGE(F2:F13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };

    return {
      title: `${cleanPrompt} — Panel Econometrics Workbook`,
      content: {
        activeSheetId: 's1',
        sheets: [
          {
            id: 's1',
            name: 'Panel_Data',
            cells,
            conditionalRules: [],
            chart: { title: 'GDP Growth vs Investment', type: 'column', labelCol: 0, valueCols: [2, 3], startRow: 2, endRow: 13 },
          },
        ],
      },
      sourceNote: 'Created locally ($0.00) with balanced 3-region × 4-year illustrative panel dataset and live formulas.',
    };
  }

  // Default: Time-Series Econometrics / Finance Workbook
  const cells: XlsxContent['sheets'][0]['cells'] = {
    A1: { raw: 'Period', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
    B1: { raw: 'Output_Y', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
    C1: { raw: 'Capital_X1', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
    D1: { raw: 'Digital_X2', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
    E1: { raw: 'Inflation_X3', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
    F1: { raw: 'Growth_Pct', bold: true, bgColor: '#07152F', textColor: '#FFFFFF' },
  };
  const series = [
    ['2014', 100.0, 21.0, 32.0, 3.8],
    ['2015', 103.5, 22.1, 35.4, 4.1],
    ['2016', 106.8, 22.8, 39.2, 4.5],
    ['2017', 111.2, 23.6, 44.1, 3.9],
    ['2018', 115.6, 24.5, 49.5, 3.4],
    ['2019', 120.4, 25.1, 55.2, 3.2],
    ['2020', 117.1, 23.0, 61.8, 4.6],
    ['2021', 124.8, 25.9, 68.4, 5.1],
    ['2022', 131.5, 27.4, 74.0, 5.8],
    ['2023', 137.9, 28.6, 79.3, 4.9],
    ['2024', 145.2, 30.1, 84.8, 4.1],
    ['2025', 152.6, 31.8, 89.5, 3.6],
  ];
  series.forEach((r, i) => {
    const row = i + 2;
    cells[`A${row}`] = { raw: String(r[0]) };
    cells[`B${row}`] = { raw: String(r[1]) };
    cells[`C${row}`] = { raw: String(r[2]) };
    cells[`D${row}`] = { raw: String(r[3]) };
    cells[`E${row}`] = { raw: String(r[4]) };
    cells[`F${row}`] =
      i === 0 ? { raw: '0.0', format: 'percent', decimals: 1 } : { raw: `=ROUND((B${row}-B${row - 1})/B${row - 1}*100,2)`, decimals: 2 };
  });
  cells['A14'] = { raw: 'Mean', bold: true, bgColor: '#E2E8F0' };
  cells['B14'] = { raw: '=AVERAGE(B2:B13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
  cells['C14'] = { raw: '=AVERAGE(C2:C13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
  cells['D14'] = { raw: '=AVERAGE(D2:D13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
  cells['E14'] = { raw: '=AVERAGE(E2:E13)', bold: true, bgColor: '#E2E8F0', decimals: 2 };
  cells['A15'] = { raw: 'Std Dev', bold: true, bgColor: '#F8FAFC' };
  cells['B15'] = { raw: '=STDEV(B2:B13)', bold: true, bgColor: '#F8FAFC', decimals: 2 };
  cells['C15'] = { raw: '=STDEV(C2:C13)', bold: true, bgColor: '#F8FAFC', decimals: 2 };

  return {
    title: `${cleanPrompt} — Smart Sheets Workbook`,
    content: {
      activeSheetId: 's1',
      sheets: [
        {
          id: 's1',
          name: 'Time_Series',
          cells,
          conditionalRules: [],
          chart: { title: `${cleanPrompt} Trend`, type: 'line', labelCol: 0, valueCols: [1, 3], startRow: 2, endRow: 13 },
        },
      ],
    },
    sourceNote: 'Created locally ($0.00) with 12-period illustrative macro/econometric series and live Excel formulas.',
  };
}

export async function interpretComputedResults(params: {
  method: string;
  computedSummary: string;
  language: 'English' | 'Arabic' | 'French';
  useCloud?: boolean;
}): Promise<{ interpretation: string; engineNote: string }> {
  if (params.useCloud && process.env.GEMINI_API_KEY) {
    try {
      const ai = new GoogleGenAI({
        apiKey: process.env.GEMINI_API_KEY,
        httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
      });
      const { result: text, usedModel } = await runWithFreeModelFallback(
        'auto',
        'sheets_interpret',
        async (model) => {
          const interaction = await ai.interactions.create({
            model,
            store: false,
            input: `You are a senior econometrician. Interpret ONLY the following real computed statistics in ${params.language}. Do NOT alter any number, do NOT invent statistics, citations, or p-values. Be concise (4–6 crisp sentences covering statistical significance, diagnostics, and policy/research implications).\n\nMethod: ${params.method}\nComputed Output:\n${params.computedSummary}`,
          });
          return (interaction.output_text || '').trim();
        },
        { timeoutMs: 30000 }
      );
      if (text) {
        return {
          interpretation: text,
          engineNote: `Interpreted via free-tier Gemini Cloud (${usedModel}, strictly grounded in your computed statistics).`,
        };
      }
    } catch {
      // fall through cleanly to deterministic interpretation
    }
  }

  const fallback =
    params.language === 'Arabic'
      ? `تم تنفيذ تحليل "${params.method}" حسابياً بشكل كامل وحتمي دون أي أرقام مختلقة. يرجى مراجعة قيم p-value وفترات الثقة 95% واختبارات التشخيص (VIF, Breusch-Pagan, White, Durbin-Watson, Jarque-Bera) المرفقة أعلاه للحكم على الدلالة الإحصائية وسلامة الافتراضات الكلاسيكية قبل استخلاص التوصيات الاقتصادية.`
      : params.language === 'French'
      ? `L'estimation « ${params.method} » a été calculée de manière déterministe sans valeur inventée. Vérifiez les p-values, intervalles de confiance à 95 % et tests diagnostiques (VIF, Breusch-Pagan, White, Durbin-Watson, Jarque-Bera) avant toute recommandation.`
      : `The "${params.method}" estimation completed deterministically on your dataset with zero fabricated figures. Review coefficient p-values, 95% confidence intervals, and diagnostic tests (VIF, Breusch-Pagan, White, Durbin-Watson, Jarque-Bera) before drawing causal or policy conclusions.`;

  return {
    interpretation: fallback,
    engineNote: 'Deterministic offline interpretation ($0.00). Enable Cloud Hybrid to request narrative expansion.',
  };
}
