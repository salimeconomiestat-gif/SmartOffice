// Pure TypeScript Quantitative Statistics & Econometrics Engine

export interface DescriptiveSummary {
  label: string;
  n: number;
  mean: number;
  median: number;
  stdDev: number;
  variance: number;
  min: number;
  max: number;
  q1: number;
  q3: number;
  iqr: number;
  skewness: number;
  excessKurtosis: number;
  jarqueBeraStat: number;
  jarqueBeraP: number;
  outlierValues: number[];
}

export interface OlsCoefficientRow {
  name: string;
  estimate: number;
  stdError: number;
  robustStdError: number;
  tStat: number;
  robustTStat: number;
  pValue: number;
  robustPValue: number;
  ciLow: number;
  ciHigh: number;
  vif: number | null;
}

export interface OlsRegressionResult {
  n: number;
  k: number;
  dfResidual: number;
  rSquared: number;
  adjRSquared: number;
  residualStdError: number;
  fStat: number;
  fPValue: number;
  aic: number;
  bic: number;
  durbinWatson: number;
  breuschPaganStat: number;
  breuschPaganP: number;
  coefficients: OlsCoefficientRow[];
  residuals: number[];
  fitted: number[];
}

export interface AdfTestResult {
  n: number;
  gamma: number;
  tStat: number;
  criticalValue5Pct: number;
  stationaryAt5Pct: boolean;
}

export interface MatrixResult {
  labels: string[];
  correlation: number[][];
  covariance: number[][];
}

// ---------- Mathematical & Distribution Helpers ----------

function logGamma(z: number): number {
  const c = [
    76.18009172947146,
    -86.50532032941677,
    24.01409824083091,
    -1.231739572450155,
    0.1208650973866179e-2,
    -0.5395239384953e-5,
  ];
  let x = z;
  let y = z;
  let tmp = x + 5.5;
  tmp -= (x + 0.5) * Math.log(tmp);
  let ser = 1.000000000190015;
  for (let j = 0; j < 6; j++) {
    y += 1;
    ser += c[j] / y;
  }
  return -tmp + Math.log((2.5066282746310005 * ser) / x);
}

function betacf(a: number, b: number, x: number): number {
  const maxIter = 120;
  const eps = 3e-7;
  const qab = a + b;
  const qap = a + 1;
  const qam = a - 1;
  let c = 1;
  let d = 1 - (qab * x) / qap;
  if (Math.abs(d) < 1e-30) d = 1e-30;
  d = 1 / d;
  let h = d;
  for (let m = 1; m <= maxIter; m++) {
    const m2 = 2 * m;
    let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < 1e-30) d = 1e-30;
    c = 1 + aa / c;
    if (Math.abs(c) < 1e-30) c = 1e-30;
    d = 1 / d;
    h *= d * c;
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < 1e-30) d = 1e-30;
    c = 1 + aa / c;
    if (Math.abs(c) < 1e-30) c = 1e-30;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < eps) break;
  }
  return h;
}

function regIncompleteBeta(a: number, b: number, x: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(logGamma(a + b) - logGamma(a) - logGamma(b) + a * Math.log(x) + b * Math.log(1 - x));
  if (x < (a + 1) / (a + b + 2)) return (bt * betacf(a, b, x)) / a;
  return 1 - (bt * betacf(b, a, 1 - x)) / b;
}

export function studentTPValue(tStat: number, df: number): number {
  if (!Number.isFinite(tStat) || df <= 0) return 1;
  const x = df / (df + tStat * tStat);
  return Math.min(1, Math.max(0, regIncompleteBeta(df / 2, 0.5, x)));
}

export function fDistPValue(fStat: number, df1: number, df2: number): number {
  if (!Number.isFinite(fStat) || fStat <= 0 || df1 <= 0 || df2 <= 0) return 1;
  const x = df2 / (df2 + df1 * fStat);
  return Math.min(1, Math.max(0, regIncompleteBeta(df2 / 2, df1 / 2, x)));
}

export function chiSquarePValue(chiSq: number, df: number): number {
  if (!Number.isFinite(chiSq) || chiSq <= 0 || df <= 0) return 1;
  if (df === 2) return Math.exp(-chiSq / 2);
  // Wilson-Hilferty normal approximation for general df >= 1
  const k = df;
  const z = (Math.pow(chiSq / k, 1 / 3) - (1 - 2 / (9 * k))) / Math.sqrt(2 / (9 * k));
  return Math.min(1, Math.max(0, 1 - normalCdf(z)));
}

function normalCdf(z: number): number {
  const t = 1 / (1 + 0.2316419 * Math.abs(z));
  const d = 0.3989422804 * Math.exp((-z * z) / 2);
  const p =
    d * t * (0.31938153 + t * (-0.356563782 + t * (1.781477937 + t * (-1.821255978 + t * 1.330274429))));
  return z > 0 ? 1 - p : p;
}

function quantileSorted(sorted: number[], p: number): number {
  if (!sorted.length) return 0;
  const idx = (sorted.length - 1) * p;
  const lo = Math.floor(idx);
  const hi = Math.ceil(idx);
  if (lo === hi) return sorted[lo];
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (idx - lo);
}

// ---------- Matrix Operations ----------

function invertMatrix(mat: number[][]): number[][] {
  const n = mat.length;
  const aug = mat.map((row, i) => [
    ...row,
    ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)),
  ]);

  for (let i = 0; i < n; i++) {
    let pivotRow = i;
    for (let r = i + 1; r < n; r++) {
      if (Math.abs(aug[r][i]) > Math.abs(aug[pivotRow][i])) pivotRow = r;
    }
    if (Math.abs(aug[pivotRow][i]) < 1e-12) {
      throw new Error('Matrix is singular or perfectly collinear.');
    }
    if (pivotRow !== i) {
      const tmp = aug[i];
      aug[i] = aug[pivotRow];
      aug[pivotRow] = tmp;
    }
    const piv = aug[i][i];
    for (let j = 0; j < 2 * n; j++) aug[i][j] /= piv;

    for (let r = 0; r < n; r++) {
      if (r === i) continue;
      const factor = aug[r][i];
      for (let j = 0; j < 2 * n; j++) {
        aug[r][j] -= factor * aug[i][j];
      }
    }
  }
  return aug.map((row) => row.slice(n));
}

function matMul(A: number[][], B: number[][]): number[][] {
  const rows = A.length;
  const cols = B[0].length;
  const inner = B.length;
  const out = Array.from({ length: rows }, () => Array(cols).fill(0));
  for (let i = 0; i < rows; i++) {
    for (let k = 0; k < inner; k++) {
      const aik = A[i][k];
      for (let j = 0; j < cols; j++) {
        out[i][j] += aik * B[k][j];
      }
    }
  }
  return out;
}

// ---------- Public Econometric & Statistical Routines ----------

export function computeDescriptiveStats(values: number[], label = 'Series'): DescriptiveSummary {
  const clean = values.filter((v) => Number.isFinite(v));
  const n = clean.length;
  if (n === 0) {
    throw new Error(`No numeric values found for ${label}.`);
  }
  const sorted = [...clean].sort((a, b) => a - b);
  const mean = clean.reduce((a, b) => a + b, 0) / n;
  const median = quantileSorted(sorted, 0.5);
  const q1 = quantileSorted(sorted, 0.25);
  const q3 = quantileSorted(sorted, 0.75);
  const iqr = q3 - q1;

  const m2 = clean.reduce((acc, v) => acc + (v - mean) ** 2, 0);
  const variance = n > 1 ? m2 / (n - 1) : 0;
  const stdDev = Math.sqrt(variance);
  const sigmaPop = Math.sqrt(m2 / n) || 1e-12;
  const skewness =
    n > 2 ? clean.reduce((acc, v) => acc + ((v - mean) / sigmaPop) ** 3, 0) / n : 0;
  const excessKurtosis =
    n > 3 ? clean.reduce((acc, v) => acc + ((v - mean) / sigmaPop) ** 4, 0) / n - 3 : 0;

  const jarqueBeraStat = (n / 6) * (skewness ** 2 + (excessKurtosis ** 2) / 4);
  const jarqueBeraP = chiSquarePValue(jarqueBeraStat, 2);

  const lowerFence = q1 - 1.5 * iqr;
  const upperFence = q3 + 1.5 * iqr;
  const outlierValues = clean.filter((v) => v < lowerFence || v > upperFence);

  return {
    label,
    n,
    mean,
    median,
    stdDev,
    variance,
    min: sorted[0],
    max: sorted[n - 1],
    q1,
    q3,
    iqr,
    skewness,
    excessKurtosis,
    jarqueBeraStat,
    jarqueBeraP,
    outlierValues,
  };
}

export function computeCorrelationMatrix(columns: Array<{ name: string; values: number[] }>): MatrixResult {
  const p = columns.length;
  const n = Math.min(...columns.map((c) => c.values.length));
  if (p === 0 || n < 2) throw new Error('Need at least 2 observations across numeric columns.');

  const means = columns.map((c) => c.values.slice(0, n).reduce((a, b) => a + b, 0) / n);
  const covariance: number[][] = Array.from({ length: p }, () => Array(p).fill(0));
  const correlation: number[][] = Array.from({ length: p }, () => Array(p).fill(0));

  for (let i = 0; i < p; i++) {
    for (let j = i; j < p; j++) {
      let s = 0;
      for (let r = 0; r < n; r++) {
        s += (columns[i].values[r] - means[i]) * (columns[j].values[r] - means[j]);
      }
      const cov = s / (n - 1);
      covariance[i][j] = cov;
      covariance[j][i] = cov;
    }
  }

  for (let i = 0; i < p; i++) {
    for (let j = 0; j < p; j++) {
      const denom = Math.sqrt(covariance[i][i] * covariance[j][j]);
      correlation[i][j] = denom > 1e-12 ? covariance[i][j] / denom : i === j ? 1 : 0;
    }
  }

  return {
    labels: columns.map((c) => c.name),
    correlation,
    covariance,
  };
}

export function runMultipleOls(
  yRaw: number[],
  xCols: Array<{ name: string; values: number[] }>
): OlsRegressionResult {
  const n = Math.min(yRaw.length, ...xCols.map((c) => c.values.length));
  const p = xCols.length;
  const k = p + 1; // + intercept
  if (n <= k + 1) {
    throw new Error(`Need at least ${k + 2} complete observations for ${p} predictor(s); got ${n}.`);
  }

  const y = yRaw.slice(0, n);
  const X: number[][] = Array.from({ length: n }, (_, i) => [1, ...xCols.map((c) => c.values[i])]);

  // X^T X and X^T y
  const XtX: number[][] = Array.from({ length: k }, () => Array(k).fill(0));
  const Xty: number[] = Array(k).fill(0);
  for (let i = 0; i < n; i++) {
    for (let a = 0; a < k; a++) {
      Xty[a] += X[i][a] * y[i];
      for (let b = 0; b < k; b++) {
        XtX[a][b] += X[i][a] * X[i][b];
      }
    }
  }

  const XtXInv = invertMatrix(XtX);
  const beta: number[] = Array(k).fill(0);
  for (let a = 0; a < k; a++) {
    for (let b = 0; b < k; b++) {
      beta[a] += XtXInv[a][b] * Xty[b];
    }
  }

  const fitted = X.map((row) => row.reduce((acc, xj, j) => acc + xj * beta[j], 0));
  const residuals = y.map((yi, i) => yi - fitted[i]);

  const yMean = y.reduce((a, b) => a + b, 0) / n;
  const rss = residuals.reduce((acc, e) => acc + e * e, 0);
  const tss = y.reduce((acc, yi) => acc + (yi - yMean) ** 2, 0);
  const dfResidual = n - k;
  const sigma2 = rss / dfResidual;
  const residualStdError = Math.sqrt(sigma2);

  const rSquared = tss > 1e-12 ? 1 - rss / tss : 1;
  const adjRSquared = 1 - ((1 - rSquared) * (n - 1)) / dfResidual;
  const ess = Math.max(0, tss - rss);
  const fStat = p > 0 && sigma2 > 1e-12 ? ess / p / sigma2 : 0;
  const fPValue = fDistPValue(fStat, p, dfResidual);

  const logLik = -0.5 * n * (Math.log(2 * Math.PI) + Math.log(Math.max(rss / n, 1e-15)) + 1);
  const aic = 2 * k - 2 * logLik;
  const bic = Math.log(n) * k - 2 * logLik;

  // Durbin-Watson statistic
  let dwNum = 0;
  for (let i = 1; i < n; i++) {
    dwNum += (residuals[i] - residuals[i - 1]) ** 2;
  }
  const durbinWatson = rss > 1e-12 ? dwNum / rss : 2;

  // White HC1 Robust Covariance Matrix: (N/(N-k)) * (X'X)^-1 * (Sum e_i^2 x_i x_i') * (X'X)^-1
  const meat: number[][] = Array.from({ length: k }, () => Array(k).fill(0));
  const hc1Scale = n / dfResidual;
  for (let i = 0; i < n; i++) {
    const e2 = residuals[i] * residuals[i] * hc1Scale;
    for (let a = 0; a < k; a++) {
      for (let b = 0; b < k; b++) {
        meat[a][b] += e2 * X[i][a] * X[i][b];
      }
    }
  }
  const robustCov = matMul(matMul(XtXInv, meat), XtXInv);

  // Breusch-Pagan test: regress scaled squared residuals g_i = e_i^2 / (RSS/n) on X -> 0.5 * ESS_aux ~ ChiSq(p)
  const meanE2 = rss / n || 1e-12;
  const g = residuals.map((e) => (e * e) / meanE2);
  const gMean = g.reduce((a, b) => a + b, 0) / n;
  const Xtg = Array(k).fill(0);
  for (let i = 0; i < n; i++) {
    for (let a = 0; a < k; a++) Xtg[a] += X[i][a] * g[i];
  }
  const bpBeta = XtXInv.map((row) => row.reduce((acc, v, j) => acc + v * Xtg[j], 0));
  const gHat = X.map((row) => row.reduce((acc, xj, j) => acc + xj * bpBeta[j], 0));
  const bpRss = g.reduce((acc, gi, i) => acc + (gi - gHat[i]) ** 2, 0);
  const bpTss = g.reduce((acc, gi) => acc + (gi - gMean) ** 2, 0);
  const bpR2 = bpTss > 1e-12 ? Math.max(0, 1 - bpRss / bpTss) : 0;
  const breuschPaganStat = n * bpR2;
  const breuschPaganP = chiSquarePValue(breuschPaganStat, p);

  // VIF for each predictor j >= 1
  const vifs: Array<number | null> = [null];
  for (let j = 0; j < p; j++) {
    if (p === 1) {
      vifs.push(1);
    } else {
      try {
        const auxY = xCols[j].values.slice(0, n);
        const auxX = xCols.filter((_, idx) => idx !== j);
        const auxRes = runSimpleR2(auxY, auxX);
        vifs.push(auxRes < 0.999999 ? 1 / (1 - auxRes) : 9999);
      } catch {
        vifs.push(null);
      }
    }
  }

  const tCrit95 = 1.96 + 2.4 / Math.max(dfResidual, 1);
  const names = ['Intercept', ...xCols.map((c) => c.name)];
  const coefficients: OlsCoefficientRow[] = names.map((name, j) => {
    const estimate = beta[j];
    const stdError = Math.sqrt(Math.max(0, sigma2 * XtXInv[j][j]));
    const robustStdError = Math.sqrt(Math.max(0, robustCov[j][j]));
    const tStat = stdError > 1e-12 ? estimate / stdError : 0;
    const robustTStat = robustStdError > 1e-12 ? estimate / robustStdError : 0;
    return {
      name,
      estimate,
      stdError,
      robustStdError,
      tStat,
      robustTStat,
      pValue: studentTPValue(tStat, dfResidual),
      robustPValue: studentTPValue(robustTStat, dfResidual),
      ciLow: estimate - tCrit95 * stdError,
      ciHigh: estimate + tCrit95 * stdError,
      vif: vifs[j],
    };
  });

  return {
    n,
    k,
    dfResidual,
    rSquared,
    adjRSquared,
    residualStdError,
    fStat,
    fPValue,
    aic,
    bic,
    durbinWatson,
    breuschPaganStat,
    breuschPaganP,
    coefficients,
    residuals,
    fitted,
  };
}

function runSimpleR2(y: number[], xCols: Array<{ name: string; values: number[] }>): number {
  const n = y.length;
  const k = xCols.length + 1;
  const X = Array.from({ length: n }, (_, i) => [1, ...xCols.map((c) => c.values[i])]);
  const XtX = Array.from({ length: k }, () => Array(k).fill(0));
  const Xty = Array(k).fill(0);
  for (let i = 0; i < n; i++) {
    for (let a = 0; a < k; a++) {
      Xty[a] += X[i][a] * y[i];
      for (let b = 0; b < k; b++) XtX[a][b] += X[i][a] * X[i][b];
    }
  }
  const inv = invertMatrix(XtX);
  const beta = inv.map((row) => row.reduce((acc, v, j) => acc + v * Xty[j], 0));
  const yMean = y.reduce((a, b) => a + b, 0) / n;
  const rss = y.reduce((acc, yi, i) => {
    const hat = X[i].reduce((s, xj, j) => s + xj * beta[j], 0);
    return acc + (yi - hat) ** 2;
  }, 0);
  const tss = y.reduce((acc, yi) => acc + (yi - yMean) ** 2, 0);
  return tss > 1e-12 ? Math.max(0, 1 - rss / tss) : 0;
}

export function runAdfUnitRoot(series: number[]): AdfTestResult {
  if (series.length < 6) throw new Error('ADF unit root test requires at least 6 observations.');
  const dy: number[] = [];
  const yLag: number[] = [];
  const dyLag: number[] = [];
  for (let t = 2; t < series.length; t++) {
    dy.push(series[t] - series[t - 1]);
    yLag.push(series[t - 1]);
    dyLag.push(series[t - 1] - series[t - 2]);
  }
  const ols = runMultipleOls(dy, [
    { name: 'y_{t-1}', values: yLag },
    { name: 'dy_{t-1}', values: dyLag },
  ]);
  const gammaRow = ols.coefficients[1];
  const criticalValue5Pct = -2.89;
  return {
    n: dy.length,
    gamma: gammaRow.estimate,
    tStat: gammaRow.tStat,
    criticalValue5Pct,
    stationaryAt5Pct: gammaRow.tStat < criticalValue5Pct,
  };
}

export function runWelchTTest(a: number[], b: number[]): {
  meanA: number;
  meanB: number;
  tStat: number;
  df: number;
  pValue: number;
} {
  if (a.length < 2 || b.length < 2) throw new Error('Welch t-test requires >= 2 values per sample.');
  const sA = computeDescriptiveStats(a, 'Sample A');
  const sB = computeDescriptiveStats(b, 'Sample B');
  const vA = sA.variance / sA.n;
  const vB = sB.variance / sB.n;
  const se = Math.sqrt(vA + vB);
  const tStat = se > 1e-12 ? (sA.mean - sB.mean) / se : 0;
  const df = (vA + vB) ** 2 / ((vA ** 2) / (sA.n - 1) + (vB ** 2) / (sB.n - 1));
  return {
    meanA: sA.mean,
    meanB: sB.mean,
    tStat,
    df,
    pValue: studentTPValue(tStat, df),
  };
}

export function runOneWayAnova(groups: number[][]): {
  fStat: number;
  dfBetween: number;
  dfWithin: number;
  pValue: number;
} {
  const valid = groups.filter((g) => g.length > 0);
  if (valid.length < 2) throw new Error('ANOVA requires at least 2 groups.');
  const all = valid.flat();
  const nTotal = all.length;
  const k = valid.length;
  const grandMean = all.reduce((a, b) => a + b, 0) / nTotal;

  let ssBetween = 0;
  let ssWithin = 0;
  for (const g of valid) {
    const gm = g.reduce((a, b) => a + b, 0) / g.length;
    ssBetween += g.length * (gm - grandMean) ** 2;
    ssWithin += g.reduce((acc, v) => acc + (v - gm) ** 2, 0);
  }
  const dfBetween = k - 1;
  const dfWithin = nTotal - k;
  const msBetween = ssBetween / dfBetween;
  const msWithin = ssWithin / Math.max(dfWithin, 1);
  const fStat = msWithin > 1e-12 ? msBetween / msWithin : 0;
  return {
    fStat,
    dfBetween,
    dfWithin,
    pValue: fDistPValue(fStat, dfBetween, dfWithin),
  };
}

export function runExponentialSmoothing(series: number[], alpha = 0.35, horizon = 3): {
  smoothed: number[];
  forecasts: number[];
} {
  if (!series.length) return { smoothed: [], forecasts: [] };
  const smoothed = [series[0]];
  for (let i = 1; i < series.length; i++) {
    smoothed.push(alpha * series[i] + (1 - alpha) * smoothed[i - 1]);
  }
  const last = smoothed[smoothed.length - 1];
  const forecasts = Array.from({ length: horizon }, () => last);
  return { smoothed, forecasts };
}

export function runGrangerCausalityTest(
  ySeries: number[],
  xSeries: number[],
  lags = 1
): {
  fStat: number;
  pValue: number;
  df1: number;
  df2: number;
  xGrangerCausesYAt5Pct: boolean;
} {
  if (ySeries.length !== xSeries.length || ySeries.length < lags + 5) {
    throw new Error(`Granger causality requires equal-length series of at least ${lags + 5} points.`);
  }
  const n = ySeries.length;
  const yTarget: number[] = [];
  const yLagCols: number[][] = Array.from({ length: lags }, () => []);
  const xLagCols: number[][] = Array.from({ length: lags }, () => []);

  for (let t = lags; t < n; t++) {
    yTarget.push(ySeries[t]);
    for (let l = 1; l <= lags; l++) {
      yLagCols[l - 1].push(ySeries[t - l]);
      xLagCols[l - 1].push(xSeries[t - l]);
    }
  }

  const restricted = runMultipleOls(
    yTarget,
    yLagCols.map((vals, i) => ({ name: `Y_lag${i + 1}`, values: vals }))
  );
  const unrestricted = runMultipleOls(yTarget, [
    ...yLagCols.map((vals, i) => ({ name: `Y_lag${i + 1}`, values: vals })),
    ...xLagCols.map((vals, i) => ({ name: `X_lag${i + 1}`, values: vals })),
  ]);

  const rssR = restricted.residuals.reduce((a, r) => a + r * r, 0);
  const rssU = unrestricted.residuals.reduce((a, r) => a + r * r, 0);
  const df1 = lags;
  const df2 = Math.max(unrestricted.dfResidual, 1);
  const fStat = rssU > 1e-12 ? Math.max(0, ((rssR - rssU) / df1) / (rssU / df2)) : 0;
  const pValue = fDistPValue(fStat, df1, df2);
  return {
    fStat,
    pValue,
    df1,
    df2,
    xGrangerCausesYAt5Pct: pValue < 0.05,
  };
}

export function runArima110Forecast(series: number[], horizon = 3): {
  phi: number;
  drift: number;
  forecasts: number[];
} {
  if (series.length < 5) {
    throw new Error('ARIMA(1,1,0) requires at least 5 time-series observations.');
  }
  const diffs: number[] = [];
  for (let i = 1; i < series.length; i++) {
    diffs.push(series[i] - series[i - 1]);
  }
  const dy = diffs.slice(1);
  const dyLag = diffs.slice(0, -1);
  const ols = runMultipleOls(dy, [{ name: 'dY_lag1', values: dyLag }]);
  const drift = ols.coefficients[0]?.estimate ?? 0;
  const phi = Math.max(-0.95, Math.min(0.95, ols.coefficients[1]?.estimate ?? 0));

  let prevLevel = series[series.length - 1];
  let prevDiff = diffs[diffs.length - 1];
  const forecasts: number[] = [];
  for (let h = 0; h < horizon; h++) {
    const nextDiff = drift + phi * prevDiff;
    const nextLevel = prevLevel + nextDiff;
    forecasts.push(Number(nextLevel.toFixed(4)));
    prevDiff = nextDiff;
    prevLevel = nextLevel;
  }
  return { phi, drift, forecasts };
}

