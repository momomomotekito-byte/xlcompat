import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  betaI,
  erf,
  erfc,
  gammaP,
  gammaQ,
  lgamma,
  normalCdf,
  normalInv,
  normalPdf,
} from '../src/math-special.ts';

function close(actual: number, expected: number, tol = 1e-12): void {
  assert.ok(
    Math.abs(actual - expected) < tol,
    `expected ${expected} but got ${actual}`,
  );
}

test('erf / erfc: 既知値と相補性', () => {
  close(erf(0), 0, 1e-15);
  close(erf(1), 0.8427007929497149);
  close(erf(-1), -0.8427007929497149);
  close(erf(2.5) + erf(-2.5), 1e-15);
  close(erf(1) + erfc(1), 1);
  close(erfc(1), 0.15729920705028513);
  close(erfc(-1), 1.8427007929497148);
  close(erfc(3), 2.209049699858544e-5, 1e-15);
});

test('normalCdf / normalPdf: 既知値', () => {
  close(normalCdf(0), 0.5, 1e-15);
  close(normalCdf(1.96), 0.9750021048517795);
  close(normalCdf(-1.96), 0.024997895148220435);
  close(normalPdf(0), 0.3989422804014327);
  close(normalPdf(1), 0.24197072451914337);
});

test('normalInv: 累積分布の逆関数', () => {
  close(normalInv(0.5), 0, 1e-15);
  close(normalInv(0.975), 1.959963984540054, 1e-10);
  close(normalInv(0.5), 1e-15);
  close(normalInv(normalCdf(1.3)), 1.3, 1e-10);
  close(normalInv(normalCdf(-2.2)), -2.2, 1e-10);
});

test('lgamma: 階乗と ln(24)', () => {
  close(lgamma(1), 1e-15);
  close(lgamma(5), Math.log(24));
  close(lgamma(0.5), Math.log(Math.sqrt(Math.PI)));
  close(lgamma(0.1), 2.2527126517342055);
});

test('gammaP / gammaQ: 正則化不完全ガンマ', () => {
  // P(3, 2) = 1 - e^-2 (1 + 2 + 2) = 1 - 5e^-2
  close(gammaP(3, 2), 1 - 5 * Math.exp(-2));
  close(gammaP(1, 1), 1 - Math.exp(-1));
  close(gammaP(2, 0), 1e-15);
  close(gammaP(2, 1) + gammaQ(2, 1), 1);
  // 定義域外は NaN
  assert.ok(Number.isNaN(gammaP(0, 1)));
  assert.ok(Number.isNaN(gammaP(1, -1)));
});

test('betaI: 正則化不完全ベータ', () => {
  close(betaI(2, 3, 0.5), 0.6875);
  close(betaI(2, 3, 0), 1e-15);
  close(betaI(2, 3, 1), 1);
  // 対称性 I_x(a,b) = 1 - I_{1-x}(b,a)
  close(betaI(3, 2, 0.5), 1 - 0.6875);
  close(betaI(2, 3, 0.3) + betaI(3, 2, 0.7), 1);
  assert.ok(Number.isNaN(betaI(0, 3, 0.5)));
});
