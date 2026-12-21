/**
 * 時系列予測関数 (FORECAST.ETS 系)。
 *
 *  - FORECAST.ETS              : Holt-Winters による予測
 *  - FORECAST.ETS.SEASONALITY  : 自己相関が最大になるラグ (周期) の検出
 *  - FORECAST.ETS.CONFINT      : 予測区間の半幅 (残差標準偏差 × 正規分位点)
 *  - FORECAST.ETS.STAT        : 平滑化パラメータ・誤差指標・検出ステップ
 *
 * Excel の規則:
 *  - 範囲引数は数値だけを使い、エラー値は伝播する
 *  - values と timeline の長さが違えば #N/A
 *  - データ不足・timeline が同一値だけ・不正なオプションは #NUM!
 *  - オプションが数値でなければ #VALUE!
 *
 * 実装は「簡易版」: timeline は不等間隔でもよい (区間ごとに線形補間し、
 * 外挿は検出ステップで行う)。欠損値の補完・重複タイムラインの集計は
 * [data_completion] / [aggregation] に従う。
 */

import { flatten } from '../evaluator.ts';
import type { ArgValue, FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber } from '../value.ts';
import type { ExcelValue, XlError } from '../value.ts';

type NumOrErr = number | XlError;

// ---------------------------------------------------------------------------
// 共通ヘルパ
// ---------------------------------------------------------------------------

function scalarOf(v: ArgValue | undefined): ExcelValue {
  if (v === undefined) return null;
  const cells = flatten(v);
  return cells[0] ?? null;
}

function numArg(v: ArgValue | undefined): NumOrErr {
  return toNumber(scalarOf(v));
}

function optNumber(v: ArgValue | undefined, fallback: number): NumOrErr {
  if (v === undefined) return fallback;
  return numArg(v);
}

/** 1 から m までの剰余 (負数でも 0..m-1)。 */
function mod(x: number, m: number): number {
  return ((x % m) + m) % m;
}

function mean(xs: number[]): number {
  if (xs.length === 0) return 0;
  let s = 0;
  for (const x of xs) s += x;
  return s / xs.length;
}

function median(xs: number[]): number {
  if (xs.length === 0) return 0;
  const s = [...xs].sort((a, b) => a - b);
  const mid = Math.floor(s.length / 2);
  return s.length % 2 === 1 ? s[mid]! : (s[mid - 1]! + s[mid]!) / 2;
}

// ---------------------------------------------------------------------------
// オプション引数
// ---------------------------------------------------------------------------

interface EtsOptions {
  seasonality: number;
  dataCompletion: number;
  aggregation: number;
}

function parseOptions(args: ArgValue[], offset: number): EtsOptions | XlError {
  const seasonality = optNumber(args[offset], 1);
  if (isError(seasonality)) return seasonality;
  const dataCompletion = optNumber(args[offset + 1], 1);
  if (isError(dataCompletion)) return dataCompletion;
  const aggregation = optNumber(args[offset + 2], 1);
  if (isError(aggregation)) return aggregation;

  if (!Number.isFinite(seasonality) || seasonality < 0 || seasonality > 8784) return ERR.NUM();
  if (dataCompletion !== 0 && dataCompletion !== 1) return ERR.NUM();
  if (!Number.isInteger(aggregation) || aggregation < 1 || aggregation > 7) return ERR.NUM();
  return { seasonality, dataCompletion, aggregation };
}

// ---------------------------------------------------------------------------
// データの読み取り
// ---------------------------------------------------------------------------

interface Pair {
  t: number;
  y: number;
}

interface Series {
  ts: number[];
  ys: number[];
  /** timeline の検出ステップ (差分の中央値) */
  step: number;
}

/** values と timeline を 1 対 1 で読み、数値の組だけを返す。 */
function readPairs(values: ArgValue | undefined, timeline: ArgValue | undefined): Pair[] | XlError {
  if (values === undefined || timeline === undefined) return ERR.NA();
  const vs = flatten(values);
  const ts = flatten(timeline);
  if (vs.length !== ts.length) return ERR.NA();

  const pairs: Pair[] = [];
  for (let i = 0; i < vs.length; i++) {
    const v = vs[i]!;
    const t = ts[i]!;
    if (isError(v)) return v;
    if (isError(t)) return t;
    if (typeof v === 'number' && typeof t === 'number' && Number.isFinite(v) && Number.isFinite(t)) {
      pairs.push({ t, y: v });
    }
  }
  return pairs;
}

/** 重複 timeline を集計し、昇順の系列にする。 */
function prepareSeries(pairs: Pair[], aggregation: number): Series | XlError {
  if (pairs.length < 2) return ERR.NUM();

  const groups = new Map<number, number[]>();
  for (const p of pairs) {
    const g = groups.get(p.t);
    if (g) g.push(p.y);
    else groups.set(p.t, [p.y]);
  }

  const ts: number[] = [...groups.keys()].sort((a, b) => a - b);
  if (ts.length < 2) return ERR.NUM();

  const ys = ts.map((t) => {
    const g = groups.get(t)!;
    switch (aggregation) {
      case 1: return mean(g);
      case 2: return g.length;
      case 3: return g.length;
      case 4: return Math.max(...g);
      case 5: return median(g);
      case 6: return Math.min(...g);
      case 7: return g.reduce((a, b) => a + b, 0);
      default: return mean(g);
    }
  });

  const diffs: number[] = [];
  for (let i = 1; i < ts.length; i++) diffs.push(ts[i]! - ts[i - 1]!);
  const step = median(diffs);
  if (!(step > 0)) return ERR.NUM();
  return { ts, ys, step };
}

/** 系列上の target の位置 (0 始まりの小数インデックス)。 */
function positionOf(series: Series, target: number): number {
  const { ts, step } = series;
  const first = ts[0]!;
  const last = ts[ts.length - 1]!;
  if (target <= first) return (target - first) / step;
  if (target >= last) return ts.length - 1 + (target - last) / step;
  for (let i = 0; i + 1 < ts.length; i++) {
    const a = ts[i]!;
    const b = ts[i + 1]!;
    if (target <= b) return i + (target - a) / (b - a);
  }
  return ts.length - 1;
}

// ---------------------------------------------------------------------------
// 周期の検出 (自己相関)
// ---------------------------------------------------------------------------

/** 線形トレンドを除いた残差の自己相関。 */
function autocorrelation(residuals: number[], lag: number): number {
  let num = 0;
  let den = 0;
  for (let i = 0; i < residuals.length; i++) {
    const r = residuals[i]!;
    den += r * r;
    if (i >= lag) num += r * residuals[i - lag]!;
  }
  return den === 0 ? 0 : num / den;
}

function detectSeasonality(ys: number[]): number {
  const n = ys.length;
  if (n < 4) return 1;

  // 線形トレンドを最小二乗で除去する
  const meanX = (n - 1) / 2;
  const meanY = mean(ys);
  let cov = 0;
  let varX = 0;
  for (let i = 0; i < n; i++) {
    cov += (i - meanX) * (ys[i]! - meanY);
    varX += (i - meanX) * (i - meanX);
  }
  const slope = varX === 0 ? 0 : cov / varX;
  const residuals = ys.map((y, i) => y - (meanY + slope * (i - meanX)));

  let bestLag = 1;
  let bestAc = 0;
  const maxLag = Math.floor(n / 2);
  for (let lag = 2; lag <= maxLag; lag++) {
    const ac = autocorrelation(residuals, lag);
    if (ac > bestAc) {
      bestAc = ac;
      bestLag = lag;
    }
  }
  // 相関が弱ければ周期性なし (Excel は 0 を返す)
  return bestAc >= 0.3 ? bestLag : 0;
}

/** seasonality 引数を実際の周期 m に解決する。 */
function resolveSeasonality(ys: number[], requested: number): number | XlError {
  if (requested === 0) return 1;
  if (requested === 1) {
    const detected = detectSeasonality(ys);
    return detected < 2 ? 1 : detected;
  }
  const m = Math.floor(requested);
  if (m < 2) return 1;
  // 1 周期分しかないと初期化できない
  if (m > Math.floor(ys.length / 2)) return ERR.NUM();
  return m;
}

// ---------------------------------------------------------------------------
// Holt-Winters
// ---------------------------------------------------------------------------

interface HwFit {
  m: number;
  multiplicative: boolean;
  alpha: number;
  beta: number;
  gamma: number;
  level: number;
  trend: number;
  seasonal: number[];
  /** 1 期先予測 (各観測点で fit した値)。未定義は評価対象外。 */
  fitted: Array<number | undefined>;
  sse: number;
}

function runHw(ys: number[], m: number, multiplicative: boolean, alpha: number, beta: number, gamma: number): HwFit {
  const n = ys.length;
  const seasonal = new Array<number>(m);
  let level: number;
  let trend: number;
  let start: number;

  if (m > 1) {
    const first = mean(ys.slice(0, m));
    const second = mean(ys.slice(m, 2 * m));
    level = first;
    trend = (second - first) / m;
    for (let j = 0; j < m; j++) {
      seasonal[j] = multiplicative ? ys[j]! / level : ys[j]! - level;
    }
    // 季節成分の平均を基準化する
    const sMean = mean(seasonal);
    for (let j = 0; j < m; j++) {
      seasonal[j] = multiplicative ? seasonal[j]! / sMean : seasonal[j]! - sMean;
    }
    start = m;
  } else {
    level = ys[0]!;
    trend = n > 1 ? ys[1]! - ys[0]! : 0;
    seasonal[0] = multiplicative ? 1 : 0;
    start = 1;
  }

  const fitted = new Array<number | undefined>(n);
  let sse = 0;
  for (let i = start; i < n; i++) {
    const y = ys[i]!;
    const s = seasonal[i % m]!;
    const pred = multiplicative ? (level + trend) * s : level + trend + s;
    fitted[i] = pred;
    const e = y - pred;
    if (Number.isFinite(e)) sse += e * e;

    const prevLevel = level;
    if (multiplicative) {
      const denom = Math.abs(s) < 1e-12 ? 1e-12 : s;
      level = alpha * (y / denom) + (1 - alpha) * (level + trend);
    } else {
      level = alpha * y + (1 - alpha) * (level + trend);
    }
    trend = beta * (level - prevLevel) + (1 - beta) * trend;
    const nextS = multiplicative
      ? gamma * (y / (Math.abs(level) < 1e-12 ? 1e-12 : level)) + (1 - gamma) * s
      : gamma * (y - level) + (1 - gamma) * s;
    seasonal[i % m] = multiplicative ? Math.max(nextS, 1e-6) : nextS;
  }

  return { m, multiplicative, alpha, beta, gamma, level, trend, seasonal, fitted, sse };
}

/** 平滑化パラメータを粗いグリッド探索で決める。 */
function fitHoltWinters(ys: number[], m: number): HwFit {
  const multiplicative = m > 1 && ys.every((y) => y > 0);
  const grid = [0.05, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9];
  let best: HwFit | undefined;
  for (const a of grid) {
    for (const b of grid) {
      if (m === 1) {
        const fit = runHw(ys, m, multiplicative, a, b, 0);
        if (!best || fit.sse < best.sse) best = fit;
      } else {
        for (const g of grid) {
          const fit = runHw(ys, m, multiplicative, a, b, g);
          if (!best || fit.sse < best.sse) best = fit;
        }
      }
    }
  }
  return best!;
}

/**
 * 整数位置 j (0 始まり、n-1 が最後の観測点) の予測値。
 * j が n-1 より小さければ過去への外挿になる。
 */
function predictAt(fit: HwFit, n: number, j: number): number {
  const h = j - (n - 1);
  const base = fit.level + h * fit.trend;
  const s = fit.seasonal[mod(j, fit.m)]!;
  return fit.multiplicative ? base * s : base + s;
}

/** 小数位置 p の予測値 (整数位置の線形補間)。 */
function forecastAt(fit: HwFit, n: number, p: number): number {
  const lo = Math.floor(p);
  const frac = p - lo;
  const f0 = predictAt(fit, n, lo);
  if (frac === 0) return f0;
  const f1 = predictAt(fit, n, lo + 1);
  return f0 + frac * (f1 - f0);
}

// ---------------------------------------------------------------------------
// 誤差指標
// ---------------------------------------------------------------------------

interface Residual {
  y: number;
  f: number;
  i: number;
}

function residualsOf(fit: HwFit, ys: number[]): Residual[] {
  const out: Residual[] = [];
  for (let i = 0; i < ys.length; i++) {
    const f = fit.fitted[i];
    if (f !== undefined) out.push({ y: ys[i]!, f, i });
  }
  return out;
}

function mae(residuals: Residual[]): number {
  return mean(residuals.map((r) => Math.abs(r.y - r.f)));
}

function rmse(residuals: Residual[]): number {
  return Math.sqrt(mean(residuals.map((r) => (r.y - r.f) ** 2)));
}

function mase(residuals: Residual[], ys: number[]): number | XlError {
  const scaleParts: number[] = [];
  for (let i = 1; i < ys.length; i++) scaleParts.push(Math.abs(ys[i]! - ys[i - 1]!));
  const scale = mean(scaleParts);
  if (!(scale > 0)) return ERR.DIV0();
  return mae(residuals) / scale;
}

function smape(residuals: Residual[]): number {
  const terms = residuals.map((r) => {
    const denom = Math.abs(r.y) + Math.abs(r.f);
    return denom === 0 ? 0 : (2 * Math.abs(r.y - r.f)) / denom;
  });
  return mean(terms) * 100;
}

/** 残差の標準偏差 (不偏分散の平方根)。残差 1 個なら 0。 */
function residualStdDev(residuals: Residual[]): number {
  const n = residuals.length;
  if (n === 0) return 0;
  const mu = mean(residuals.map((r) => r.y - r.f));
  let ss = 0;
  for (const r of residuals) ss += (r.y - r.f - mu) ** 2;
  return Math.sqrt(ss / Math.max(1, n - 1));
}

// ---------------------------------------------------------------------------
// 正規分布の逆関数 (Acklam 近似)
// ---------------------------------------------------------------------------

function inverseNormal(p: number): number {
  if (!(p > 0 && p < 1)) return 0;
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const pLow = 0.02425;
  const pHigh = 1 - pLow;
  let q: number;
  let r: number;
  if (p < pLow) {
    q = Math.sqrt(-2 * Math.log(p));
    return (((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) / ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
  }
  if (p <= pHigh) {
    q = p - 0.5;
    r = q * q;
    return (((((a[0]! * r + a[1]!) * r + a[2]!) * r + a[3]!) * r + a[4]!) * r + a[5]!) * q / (((((b[0]! * r + b[1]!) * r + b[2]!) * r + b[3]!) * r + b[4]!) * r + 1);
  }
  q = Math.sqrt(-2 * Math.log(1 - p));
  return -(((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) / ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
}

// ---------------------------------------------------------------------------
// モデルの組み立て
// ---------------------------------------------------------------------------

interface Model {
  series: Series;
  fit: HwFit;
}

function buildModel(values: ArgValue | undefined, timeline: ArgValue | undefined, options: EtsOptions): Model | XlError {
  const pairs = readPairs(values, timeline);
  if (isError(pairs)) return pairs;
  const series = prepareSeries(pairs, options.aggregation);
  if (isError(series)) return series;
  const m = resolveSeasonality(series.ys, options.seasonality);
  if (isError(m)) return m;
  return { series, fit: fitHoltWinters(series.ys, m) };
}

// ---------------------------------------------------------------------------
// FORECAST.ETS
// ---------------------------------------------------------------------------

export const FORECAST_ETS: FunctionImpl = (args) => {
  const options = parseOptions(args, 3);
  if (isError(options)) return options;
  const target = numArg(args[0]);
  if (isError(target)) return target;

  const model = buildModel(args[1], args[2], options);
  if (isError(model)) return model;

  const p = positionOf(model.series, target);
  const v = forecastAt(model.fit, model.series.ys.length, p);
  return Number.isFinite(v) ? v : ERR.NUM();
};

// ---------------------------------------------------------------------------
// FORECAST.ETS.SEASONALITY
// ---------------------------------------------------------------------------

export const FORECAST_ETS_SEASONALITY: FunctionImpl = (args) => {
  const options = parseOptions(args, 2);
  if (isError(options)) return options;

  const pairs = readPairs(args[0], args[1]);
  if (isError(pairs)) return pairs;
  const series = prepareSeries(pairs, options.aggregation);
  if (isError(series)) return series;
  if (series.ys.length < 3) return ERR.NUM();

  return detectSeasonality(series.ys);
};

// ---------------------------------------------------------------------------
// FORECAST.ETS.CONFINT
// ---------------------------------------------------------------------------

export const FORECAST_ETS_CONFINT: FunctionImpl = (args) => {
  const confidence = optNumber(args[3], 0.95);
  if (isError(confidence)) return confidence;
  if (!(confidence > 0 && confidence < 1)) return ERR.NUM();

  const options = parseOptions(args, 4);
  if (isError(options)) return options;
  const target = numArg(args[0]);
  if (isError(target)) return target;

  const model = buildModel(args[1], args[2], options);
  if (isError(model)) return model;

  // target が予測範囲内かどうかは半幅に影響させない (簡易実装)
  const residuals = residualsOf(model.fit, model.series.ys);
  const sd = residualStdDev(residuals);
  return inverseNormal((1 + confidence) / 2) * sd;
};

// ---------------------------------------------------------------------------
// FORECAST.ETS.STAT
// ---------------------------------------------------------------------------

export const FORECAST_ETS_STAT: FunctionImpl = (args) => {
  const statType = numArg(args[2]);
  if (isError(statType)) return statType;
  if (!Number.isInteger(statType) || statType < 1 || statType > 8) return ERR.NUM();

  const options = parseOptions(args, 3);
  if (isError(options)) return options;

  const model = buildModel(args[0], args[1], options);
  if (isError(model)) return model;

  const { fit, series } = model;
  const residuals = residualsOf(fit, series.ys);

  switch (statType) {
    case 1: return fit.alpha;
    case 2: return fit.beta;
    case 3: return fit.gamma;
    case 4: return mase(residuals, series.ys);
    case 5: return smape(residuals);
    case 6: return mae(residuals);
    case 7: return rmse(residuals);
    case 8: return series.step;
    default: return ERR.NUM();
  }
};

// ---------------------------------------------------------------------------

export const FORECAST_FUNCTIONS: Record<string, FunctionImpl> = {
  'FORECAST.ETS': FORECAST_ETS,
  'FORECAST.ETS.SEASONALITY': FORECAST_ETS_SEASONALITY,
  'FORECAST.ETS.CONFINT': FORECAST_ETS_CONFINT,
  'FORECAST.ETS.STAT': FORECAST_ETS_STAT,
};
