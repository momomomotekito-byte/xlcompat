/**
 * 財務関数と情報関数。
 *
 * 財務: NPV, IRR, PMT, FV, PV, RATE, NPER, XNPV, XIRR, IPMT, PPMT, SLN, EFFECT, NOMINAL
 * 情報: ISERROR, ISERR, ISNA, ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISLOGICAL,
 *       ISEVEN, ISODD, NA, TYPE, ERROR.TYPE, N
 *
 * 収束が必要な IRR / XIRR / RATE はニュートン法を試し、失敗したら
 * 符号変化を探して二分法にフォールバックする。収束しなければ #NUM!。
 */
import { type FunctionImpl } from '../evaluator.ts';
/** NPV(rate, value1, [value2], ...) — 1 期目から割り引く。 */
export declare const NPV: FunctionImpl;
/** IRR(values, [guess]) */
export declare const IRR: FunctionImpl;
/** PMT(rate, nper, pv, [fv], [type]) */
export declare const PMT: FunctionImpl;
/** FV(rate, nper, pmt, [pv], [type]) */
export declare const FV: FunctionImpl;
/** PV(rate, nper, pmt, [fv], [type]) */
export declare const PV: FunctionImpl;
/** RATE(nper, pmt, pv, [fv], [type], [guess]) */
export declare const RATE: FunctionImpl;
/** NPER(rate, pmt, pv, [fv], [type]) */
export declare const NPER: FunctionImpl;
/** XNPV(rate, values, dates) */
export declare const XNPV: FunctionImpl;
/** XIRR(values, dates, [guess]) */
export declare const XIRR: FunctionImpl;
/** IPMT(rate, per, nper, pv, [fv], [type]) */
export declare const IPMT: FunctionImpl;
/** PPMT(rate, per, nper, pv, [fv], [type]) */
export declare const PPMT: FunctionImpl;
/** SLN(cost, salvage, life) */
export declare const SLN: FunctionImpl;
/** EFFECT(nominal_rate, npery) */
export declare const EFFECT: FunctionImpl;
/** NOMINAL(effect_rate, npery) */
export declare const NOMINAL: FunctionImpl;
export declare const ISERROR: FunctionImpl;
export declare const ISERR: FunctionImpl;
export declare const ISNA: FunctionImpl;
export declare const ISNUMBER: FunctionImpl;
export declare const ISTEXT: FunctionImpl;
export declare const ISNONTEXT: FunctionImpl;
export declare const ISBLANK: FunctionImpl;
export declare const ISLOGICAL: FunctionImpl;
export declare const ISEVEN: FunctionImpl;
export declare const ISODD: FunctionImpl;
export declare const NA: FunctionImpl;
export declare const TYPE: FunctionImpl;
export declare const ERROR_TYPE: FunctionImpl;
export declare const N: FunctionImpl;
export declare const FINANCIAL_FUNCTIONS: Record<string, FunctionImpl>;
