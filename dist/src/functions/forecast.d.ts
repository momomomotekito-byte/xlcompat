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
import type { FunctionImpl } from '../evaluator.ts';
export declare const FORECAST_ETS: FunctionImpl;
export declare const FORECAST_ETS_SEASONALITY: FunctionImpl;
export declare const FORECAST_ETS_CONFINT: FunctionImpl;
export declare const FORECAST_ETS_STAT: FunctionImpl;
export declare const FORECAST_FUNCTIONS: Record<string, FunctionImpl>;
