/**
 * 財務関数 (その 2)。
 *
 * 年金系:   CUMIPMT, CUMPRINC, ISPMT, FVSCHEDULE, PDURATION, RRI
 * 端数処理: DOLLARDE, DOLLARFR
 * 短期証券: TBILLPRICE, TBILLYIELD, TBILLEQ
 * 債券/利付: COUPNUM, COUPPCD, COUPNCD, COUPDAYBS, COUPDAYS, COUPDAYSNC,
 *           PRICE, YIELD, DURATION, MDURATION
 * その他:   ACCRINT, DISC, INTRATE, RECEIVED
 *
 * 日付は Excel のシリアル値。日数計算の基準 (basis) は
 *   0: US 30/360, 1: actual/actual, 2: actual/360, 3: actual/365, 4: 欧州 30/360
 * をサポートする。
 */
import { type FunctionImpl } from '../evaluator.ts';
/** CUMIPMT(rate, nper, pv, start_period, end_period, type) */
export declare const CUMIPMT: FunctionImpl;
/** CUMPRINC(rate, nper, pv, start_period, end_period, type) */
export declare const CUMPRINC: FunctionImpl;
/** ISPMT(rate, per, nper, pv) — 元本均等返済の per 期目利息。 */
export declare const ISPMT: FunctionImpl;
/** FVSCHEDULE(principal, schedule) */
export declare const FVSCHEDULE: FunctionImpl;
/** PDURATION(rate, pv, fv) */
export declare const PDURATION: FunctionImpl;
/** RRI(nper, pv, fv) */
export declare const RRI: FunctionImpl;
/** DOLLARDE(fractional_dollar, fraction) */
export declare const DOLLARDE: FunctionImpl;
/** DOLLARFR(decimal_dollar, fraction) */
export declare const DOLLARFR: FunctionImpl;
/** TBILLPRICE(settlement, maturity, discount) */
export declare const TBILLPRICE: FunctionImpl;
/** TBILLYIELD(settlement, maturity, price) */
export declare const TBILLYIELD: FunctionImpl;
/** TBILLEQ(settlement, maturity, discount) */
export declare const TBILLEQ: FunctionImpl;
/** COUPPCD(settlement, maturity, frequency, [basis]) */
export declare const COUPPCD: FunctionImpl;
/** COUPNCD(settlement, maturity, frequency, [basis]) */
export declare const COUPNCD: FunctionImpl;
/** COUPNUM(settlement, maturity, frequency, [basis]) */
export declare const COUPNUM: FunctionImpl;
/** COUPDAYBS(settlement, maturity, frequency, [basis]) */
export declare const COUPDAYBS: FunctionImpl;
/** COUPDAYS(settlement, maturity, frequency, [basis]) */
export declare const COUPDAYS: FunctionImpl;
/** COUPDAYSNC(settlement, maturity, frequency, [basis]) */
export declare const COUPDAYSNC: FunctionImpl;
/** PRICE(settlement, maturity, rate, yld, redemption, frequency, [basis]) */
export declare const PRICE: FunctionImpl;
/** YIELD(settlement, maturity, rate, pr, redemption, frequency, [basis]) */
export declare const YIELD: FunctionImpl;
/** DURATION(settlement, maturity, coupon, yld, frequency, [basis]) */
export declare const DURATION: FunctionImpl;
/** MDURATION(settlement, maturity, coupon, yld, frequency, [basis]) */
export declare const MDURATION: FunctionImpl;
/** DISC(settlement, maturity, pr, redemption, [basis]) */
export declare const DISC: FunctionImpl;
/** INTRATE(settlement, maturity, investment, redemption, [basis]) */
export declare const INTRATE: FunctionImpl;
/** RECEIVED(settlement, maturity, investment, discount, [basis]) */
export declare const RECEIVED: FunctionImpl;
/**
 * ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method])
 * 発行日 (または first_interest) から決済日までの経過利息をクーポン期間ごとに按分して合計する。
 */
export declare const ACCRINT: FunctionImpl;
export declare const FINANCIAL2_FUNCTIONS: Record<string, FunctionImpl>;
