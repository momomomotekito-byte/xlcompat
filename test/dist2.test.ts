import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, FUNCTIONS, Sheet } from '../src/index.ts';
import { DIST2_FUNCTIONS } from '../src/functions/dist2.ts';
import { XlError } from '../src/value.ts';
import type { ExcelValue } from '../src/value.ts';

/** 既存の関数表に DIST2_FUNCTIONS を合成したもの。 */
const FNS = new Map([...FUNCTIONS, ...Object.entries(DIST2_FUNCTIONS)]);

function rc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

function close(actual: ExcelValue, expected: number, tol = 1e-6): void {
  assert.equal(typeof actual, 'number', `number expected, got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) <= tol,
    `${String(actual)} != ${expected} (tol ${tol})`,
  );
}

function errCode(v: ExcelValue): string {
  assert.ok(v instanceof XlError, `error expected, got ${String(v)}`);
  return (v as XlError).code;
}

/* ------------------------------ ベータ分布 ------------------------------ */

test('BETA.DIST', () => {
  // Beta(2,3) の cdf = 12(x^2/2 - 2x^3/3 + x^4/4)
  close(rc('=BETA.DIST(0.5,2,3,TRUE)'), 0.6875, 1e-12);
  // pdf = 12 x (1-x)^2
  close(rc('=BETA.DIST(0.5,2,3,FALSE)'), 1.5, 1e-12);
  // 区間 [0,10] にリスケールしても同じ
  close(rc('=BETA.DIST(5,2,3,TRUE,0,10)'), 0.6875, 1e-12);
  close(rc('=BETA.DIST(0,2,3,TRUE)'), 0, 1e-12);
  assert.equal(errCode(rc('=BETA.DIST(-1,2,3,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=BETA.DIST(0.5,0,3,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=BETA.DIST(0.5,2,3,TRUE,1,1)')), '#NUM!');
  assert.equal(errCode(rc('=BETA.DIST("x",2,3,TRUE)')), '#VALUE!');
});

test('BETA.INV', () => {
  close(rc('=BETA.INV(0.6875,2,3)'), 0.5, 1e-10);
  close(rc('=BETA.INV(0.6875,2,3,0,10)'), 5, 1e-10);
  close(rc('=BETA.INV(1,2,3,2,4)'), 4, 1e-12);
  // 往復
  const y = rc('=BETA.DIST(0.3,4,5,TRUE)');
  close(rc(`=BETA.INV(${String(y)},4,5)`), 0.3, 1e-8);
  assert.equal(errCode(rc('=BETA.INV(0,2,3)')), '#NUM!');
  assert.equal(errCode(rc('=BETA.INV(1.1,2,3)')), '#NUM!');
  assert.equal(errCode(rc('=BETA.INV(0.5,-1,3)')), '#NUM!');
});

/* ------------------------------ カイ二乗分布 ---------------------------- */

test('CHISQ.DIST', () => {
  close(rc('=CHISQ.DIST(2,2,TRUE)'), 1 - Math.exp(-1), 1e-12);
  close(rc('=CHISQ.DIST(2,2,FALSE)'), 0.5 * Math.exp(-1), 1e-12);
  close(rc('=CHISQ.DIST(0,2,TRUE)'), 0, 1e-12);
  close(rc('=CHISQ.DIST(4,4,TRUE)'), 1 - 3 * Math.exp(-2), 1e-12);
  assert.equal(errCode(rc('=CHISQ.DIST(-1,2,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=CHISQ.DIST(1,0,TRUE)')), '#NUM!');
});

test('CHISQ.INV / CHISQ.DIST.RT', () => {
  close(rc('=CHISQ.INV(0.6321205588285577,2)'), 2, 1e-8);
  close(rc('=CHISQ.INV(0,5)'), 0, 1e-12);
  close(rc('=CHISQ.DIST.RT(2,2)'), Math.exp(-1), 1e-12);
  close(rc('=CHISQ.DIST(3,5,TRUE)') + rc('=CHISQ.DIST.RT(3,5)'), 1, 1e-12);
  close(rc('=CHISQ.INV(CHISQ.DIST(3.7,6,TRUE),6)'), 3.7, 1e-8);
  assert.equal(errCode(rc('=CHISQ.INV(1,2)')), '#NUM!');
  assert.equal(errCode(rc('=CHISQ.INV(-0.1,2)')), '#NUM!');
  assert.equal(errCode(rc('=CHISQ.DIST.RT(-1,2)')), '#NUM!');
});

/* -------------------------------- F 分布 ------------------------------- */

test('F.DIST / F.INV', () => {
  close(rc('=F.DIST(1,2,2,TRUE)'), 0.5, 1e-12);
  close(rc('=F.INV(0.5,2,2)'), 1, 1e-10);
  // 逆数関係: F(x; d1, d2) + F(1/x; d2, d1) = 1
  close(rc('=F.DIST(2,5,7,TRUE)') + rc('=F.DIST(0.5,7,5,TRUE)'), 1, 1e-10);
  // 往復
  close(rc('=F.INV(F.DIST(2,5,7,TRUE),5,7)'), 2, 1e-8);
  assert.equal(errCode(rc('=F.DIST(-1,2,2,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=F.DIST(1,0,2,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=F.INV(1,2,2)')), '#NUM!');
});

/* -------------------------------- t 分布 ------------------------------- */

test('T.DIST', () => {
  close(rc('=T.DIST(0,10,TRUE)'), 0.5, 1e-12);
  close(rc('=T.DIST(2.228138852,10,TRUE)'), 0.975, 1e-6);
  // 対称性
  close(rc('=T.DIST(-1,10,TRUE)') + rc('=T.DIST(1,10,TRUE)'), 1, 1e-12);
  close(rc('=T.DIST(-1,10,FALSE)'), rc('=T.DIST(1,10,FALSE)') as number, 1e-15);
  assert.equal(errCode(rc('=T.DIST(0,0,TRUE)')), '#NUM!');
});

test('T.INV', () => {
  close(rc('=T.INV(0.975,10)'), 2.228138852, 1e-6);
  close(rc('=T.INV(0.025,10)'), -2.228138852, 1e-6);
  close(rc('=T.INV(0.5,10)'), 0, 1e-12);
  close(rc('=T.INV(T.DIST(1.3,9,TRUE),9)'), 1.3, 1e-8);
  assert.equal(errCode(rc('=T.INV(0,10)')), '#NUM!');
  assert.equal(errCode(rc('=T.INV(1,10)')), '#NUM!');
  assert.equal(errCode(rc('=T.INV(0.5,0)')), '#NUM!');
});

test('T.DIST.2T / T.INV.2T', () => {
  close(rc('=T.DIST.2T(2.228138852,10)'), 0.05, 1e-6);
  close(rc('=T.INV.2T(0.05,10)'), 2.228138852, 1e-6);
  close(rc('=T.INV.2T(1,10)'), 0, 1e-12);
  close(rc('=T.DIST.2T(T.INV.2T(0.1,7),7)'), 0.1, 1e-8);
  assert.equal(errCode(rc('=T.DIST.2T(-1,10)')), '#NUM!');
  assert.equal(errCode(rc('=T.INV.2T(0,10)')), '#NUM!');
});

/* ------------------------------ ガンマ分布 ----------------------------- */

test('GAMMA.DIST / GAMMA.INV', () => {
  close(rc('=GAMMA.DIST(1,1,1,TRUE)'), 1 - Math.exp(-1), 1e-12);
  close(rc('=GAMMA.DIST(1,1,1,FALSE)'), Math.exp(-1), 1e-12);
  // P(2, x) = 1 - e^-x (1 + x)
  close(rc('=GAMMA.DIST(2,2,3,TRUE)'), 1 - Math.exp(-2 / 3) * (1 + 2 / 3), 1e-12);
  close(rc('=GAMMA.INV(0.6321205588285577,1,1)'), 1, 1e-8);
  close(rc('=GAMMA.INV(GAMMA.DIST(2.5,3,2,TRUE),3,2)'), 2.5, 1e-8);
  assert.equal(errCode(rc('=GAMMA.DIST(-1,1,1,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMA.DIST(1,0,1,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMA.INV(0.5,1,0)')), '#NUM!');
});

/* ------------------------------ 超幾何分布 ----------------------------- */

test('HYPGEOM.DIST', () => {
  // N=20, K=8, n=4
  close(rc('=HYPGEOM.DIST(1,4,8,20,FALSE)'), 1760 / 4845, 1e-12);
  close(rc('=HYPGEOM.DIST(1,4,8,20,TRUE)'), 2255 / 4845, 1e-12);
  close(rc('=HYPGEOM.DIST(0,4,8,20,TRUE)'), 495 / 4845, 1e-12);
  close(rc('=HYPGEOM.DIST(4,4,8,20,TRUE)'), 1, 1e-12);
  assert.equal(errCode(rc('=HYPGEOM.DIST(9,4,8,20,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=HYPGEOM.DIST(1,30,8,20,TRUE)')), '#NUM!');
});

/* ----------------------------- 対数正規分布 ---------------------------- */

test('LOGNORM.DIST / LOGNORM.INV', () => {
  close(rc('=LOGNORM.DIST(1,0,1,TRUE)'), 0.5, 1e-6);
  close(rc('=LOGNORM.DIST(1,0,1,FALSE)'), 1 / Math.sqrt(2 * Math.PI), 1e-6);
  close(rc('=LOGNORM.INV(0.5,0,1)'), 1, 1e-6);
  close(rc('=LOGNORM.INV(LOGNORM.DIST(3,1,0.5,TRUE),1,0.5)'), 3, 1e-5);
  assert.equal(errCode(rc('=LOGNORM.DIST(0,0,1,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=LOGNORM.DIST(1,0,0,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=LOGNORM.INV(0,0,1)')), '#NUM!');
  assert.equal(errCode(rc('=LOGNORM.INV(0.5,0,-1)')), '#NUM!');
});

/* ----------------------------- 負の二項分布 ---------------------------- */

test('NEGBINOM.DIST', () => {
  close(rc('=NEGBINOM.DIST(0,5,0.25,TRUE)'), Math.pow(0.25, 5), 1e-15);
  close(rc('=NEGBINOM.DIST(0,5,0.25,FALSE)'), Math.pow(0.25, 5), 1e-15);
  // 累積の差分 = 質量
  close(
    (rc('=NEGBINOM.DIST(10,5,0.25,TRUE)') as number) -
      (rc('=NEGBINOM.DIST(9,5,0.25,TRUE)') as number),
    rc('=NEGBINOM.DIST(10,5,0.25,FALSE)') as number,
    1e-14,
  );
  close(rc('=NEGBINOM.DIST(1000,5,0.25,TRUE)'), 1, 1e-6);
  assert.equal(errCode(rc('=NEGBINOM.DIST(-1,5,0.25,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=NEGBINOM.DIST(1,0,0.25,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=NEGBINOM.DIST(1,5,1.5,TRUE)')), '#NUM!');
});

/* ------------------------------- ワイブル ------------------------------ */

test('WEIBULL.DIST', () => {
  close(rc('=WEIBULL.DIST(105,20,100,TRUE)'), 1 - Math.exp(-Math.pow(1.05, 20)), 1e-12);
  close(
    rc('=WEIBULL.DIST(105,20,100,FALSE)'),
    (20 / 100) * Math.pow(1.05, 19) * Math.exp(-Math.pow(1.05, 20)),
    1e-12,
  );
  close(rc('=WEIBULL.DIST(0,2,3,TRUE)'), 0, 1e-12);
  assert.equal(errCode(rc('=WEIBULL.DIST(-1,2,3,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=WEIBULL.DIST(1,0,3,TRUE)')), '#NUM!');
});

/* --------------------------- 二項分布 (区間) --------------------------- */

test('BINOM.DIST.RANGE', () => {
  close(rc('=BINOM.DIST.RANGE(10,0.5,5)'), 252 / 1024, 1e-15);
  close(rc('=BINOM.DIST.RANGE(10,0.5,3,5)'), 582 / 1024, 1e-15);
  close(rc('=BINOM.DIST.RANGE(10,0.5,0,10)'), 1, 1e-12);
  close(rc('=BINOM.DIST.RANGE(10,0.5)'), 1 / 1024, 1e-15);
  assert.equal(errCode(rc('=BINOM.DIST.RANGE(10,0.5,11)')), '#NUM!');
  assert.equal(errCode(rc('=BINOM.DIST.RANGE(10,0.5,5,4)')), '#NUM!');
  assert.equal(errCode(rc('=BINOM.DIST.RANGE(10,1.5,5)')), '#NUM!');
});

/* ------------------------------ 信頼区間 ------------------------------- */

test('CONFIDENCE.NORM / CONFIDENCE.T', () => {
  close(rc('=CONFIDENCE.NORM(0.05,2.5,50)'), 0.692951912, 1e-6);
  close(rc('=CONFIDENCE.T(0.05,1,50)'), 0.284196, 1e-5);
  close(rc('=CONFIDENCE.T(0.05,2,50)'), 2 * (rc('=CONFIDENCE.T(0.05,1,50)') as number), 1e-10);
  assert.equal(errCode(rc('=CONFIDENCE.NORM(0,1,10)')), '#NUM!');
  assert.equal(errCode(rc('=CONFIDENCE.NORM(0.05,1,0)')), '#NUM!');
  assert.equal(errCode(rc('=CONFIDENCE.T(0.05,1,1)')), '#DIV/0!');
});
