/**
 * 財務関数 (その 3)。
 *
 * 投資:   MIRR
 * 減価:   SYD, VDB, AMORDEGRC, AMORLINC
 * 証券:   YIELDDISC, YIELDMAT, ACCRINTM
 *
 * 日付は Excel のシリアル値。日数計算の基準 (basis) は
 *   0: US 30/360, 1: actual/actual, 2: actual/360, 3: actual/365, 4: 欧州 30/360
 * をサポートする。
 */
import { type FunctionImpl } from '../evaluator.ts';
/**
 * MIRR(values, finance_rate, reinvest_rate)
 * 負のキャッシュフローは finance_rate で現在価値に、正のキャッシュフローは
 * reinvest_rate で期末価値に割り引き、その比から内部収益率を求める。
 */
export declare const MIRR: FunctionImpl;
/** SYD(cost, salvage, life, per) — 級数法 (合計桁数法)。 */
export declare const SYD: FunctionImpl;
/**
 * VDB(cost, salvage, life, start_period, end_period, [factor], [no_switch])
 * 倍率法 (既定 2) の減価償却。no_switch が偽なら定額法の方が大きくなった
 * 時点で定額法へ切り替える。start/end は端数でもよい。
 */
export declare const VDB: FunctionImpl;
/**
 * AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis])
 * フランス式の定額償却。初回は購入日から最初の期末までの按分。
 */
export declare const AMORLINC: FunctionImpl;
/**
 * AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis])
 * フランス式の逓減償却。償却率に耐用年数に応じた係数を掛ける。
 */
export declare const AMORDEGRC: FunctionImpl;
/**
 * YIELDDISC(settlement, maturity, pr, redemption, [basis])
 * 割引証券 (利息なし) の年利回り。
 */
export declare const YIELDDISC: FunctionImpl;
/**
 * YIELDMAT(settlement, maturity, issue, rate, pr, [basis])
 * 満期に利息を支払う証券の年利回り。
 */
export declare const YIELDMAT: FunctionImpl;
/**
 * ACCRINTM(issue, settlement, rate, par, [basis])
 * 満期に利息を支払う証券の発行日から決済日までの経過利息。
 *
 * 6 引数で呼ばれた場合は (issue, first_interest, settlement, rate, par, [basis])
 * とも解釈する (満期利息付き証券では first_interest は計算に使わない)。
 */
export declare const ACCRINTM: FunctionImpl;
/** ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]) */
export declare const ODDFPRICE: FunctionImpl;
/** ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]) */
export declare const ODDFYIELD: FunctionImpl;
/** ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]) */
export declare const ODDLPRICE: FunctionImpl;
/** ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]) */
export declare const ODDLYIELD: FunctionImpl;
export declare const FINANCIAL3_FUNCTIONS: Record<string, FunctionImpl>;
