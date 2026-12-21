import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { ENG2_FUNCTIONS } from '../src/functions/eng2.ts';
import type { FunctionImpl } from '../src/evaluator.ts';
import type { ExcelValue } from '../src/value.ts';

// index.ts は編集しない。eng2 関数だけを合成した関数表で評価する。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(ENG2_FUNCTIONS),
]);

function calc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, ALL);
}

const ERROR_CODE = (v: ExcelValue): string | null => (v instanceof XlError ? v.code : null);

/** 数値 (または数値文字列) を近似的に比較する。 */
function near(actual: ExcelValue, expected: number, eps = 1e-9): void {
  assert.equal(typeof actual, 'number', `expected number, got ${String(actual)}`);
  const a = actual as number;
  assert.ok(
    Math.abs(a - expected) <= eps * Math.max(1, Math.abs(expected)),
    `expected ~${expected}, got ${a}`,
  );
}

/** 複素数文字列の実部・虚部を近似的に比較する。 */
function assertComplex(actual: ExcelValue, re: number, im: number): void {
  assert.equal(typeof actual, 'string', `expected complex string, got ${String(actual)}`);
  const text = actual as string;
  // 表示形式は "a+bi" / "a-bi" / "bi" / "i" / "a"
  const parsePart = (s: string, imag: boolean): number => {
    if (s === '' || s === '+') return imag ? 1 : 0;
    if (s === '-') return imag ? -1 : 0;
    return Number(s);
  };
  let gotRe = 0;
  let gotIm = 0;
  if (!text.endsWith('i')) {
    gotRe = Number(text);
  } else {
    const body = text.slice(0, -1);
    let split = -1;
    for (let i = body.length - 1; i > 0; i--) {
      const ch = body[i];
      if ((ch === '+' || ch === '-') && body[i - 1] !== 'e' && body[i - 1] !== 'E') {
        split = i;
        break;
      }
    }
    if (split > 0) {
      gotRe = parsePart(body.slice(0, split), false);
      gotIm = parsePart(body.slice(split), true);
    } else {
      gotIm = parsePart(body, true);
    }
  }
  near(gotRe, re);
  near(gotIm, im);
}

// ---------------------------------------------------------------------------
// CONVERT
// ---------------------------------------------------------------------------

test('CONVERT: 長さ', () => {
  near(calc('=CONVERT(1,"m","cm")'), 100);
  near(calc('=CONVERT(1,"km","m")'), 1000);
  near(calc('=CONVERT(1,"in","cm")'), 2.54);
  near(calc('=CONVERT(1,"ft","in")'), 12);
  near(calc('=CONVERT(1,"yd","m")'), 0.9144);
  near(calc('=CONVERT(1,"mi","m")'), 1609.344);
  near(calc('=CONVERT(1,"Nmi","m")'), 1852);
  near(calc('=CONVERT(1000,"mm","m")'), 1);
});

test('CONVERT: 重さ', () => {
  near(calc('=CONVERT(1,"kg","g")'), 1000);
  near(calc('=CONVERT(1,"lbm","g")'), 453.59237);
  near(calc('=CONVERT(1,"ozm","g")'), 28.349523125);
  near(calc('=CONVERT(1,"ton","kg")'), 907.18474);
});

test('CONVERT: 時間', () => {
  near(calc('=CONVERT(1,"day","hr")'), 24);
  near(calc('=CONVERT(1,"hr","min")'), 60);
  near(calc('=CONVERT(1,"min","sec")'), 60);
  near(calc('=CONVERT(1,"yr","day")'), 365.25);
});

test('CONVERT: 温度', () => {
  near(calc('=CONVERT(0,"C","F")'), 32);
  near(calc('=CONVERT(100,"C","K")'), 373.15);
  near(calc('=CONVERT(32,"F","C")'), 0);
  near(calc('=CONVERT(273.15,"K","C")'), 0);
  near(calc('=CONVERT(-40,"C","F")'), -40);
  near(calc('=CONVERT(5,"C","C")'), 5);
});

test('CONVERT: 体積・面積', () => {
  near(calc('=CONVERT(1,"gal","l")'), 3.785411784);
  near(calc('=CONVERT(1,"m3","l")'), 1000);
  near(calc('=CONVERT(1,"qt","pt")'), 2);
  near(calc('=CONVERT(1,"cup","floz")'), 8);
  near(calc('=CONVERT(1,"ha","m2")'), 10000);
  near(calc('=CONVERT(1,"ac","m2")'), 4046.8564224);
  near(calc('=CONVERT(1,"ft2","in2")'), 144);
});

test('CONVERT: 速度・情報量', () => {
  near(calc('=CONVERT(1,"mph","m/s")'), 0.44704);
  near(calc('=CONVERT(1,"kn","m/s")'), 1852 / 3600);
  near(calc('=CONVERT(1,"m/s","mph")'), 1 / 0.44704);
  near(calc('=CONVERT(1,"byte","bit")'), 8);
  near(calc('=CONVERT(8,"bit","byte")'), 1);
});

test('CONVERT: 次元違い・未知の単位は #N/A、絶対零度未満は #NUM!', () => {
  assert.equal(ERROR_CODE(calc('=CONVERT(1,"m","kg")')), '#N/A');
  assert.equal(ERROR_CODE(calc('=CONVERT(1,"m","xyz")')), '#N/A');
  assert.equal(ERROR_CODE(calc('=CONVERT(1,"C","m")')), '#N/A');
  assert.equal(ERROR_CODE(calc('=CONVERT(-1,"K","C")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=CONVERT(1/0,"m","cm")')), '#DIV/0!'); // エラー伝播
});

// ---------------------------------------------------------------------------
// BITLSHIFT / BITRSHIFT
// ---------------------------------------------------------------------------

test('BITLSHIFT / BITRSHIFT: 基本', () => {
  assert.equal(calc('=BITLSHIFT(6,1)'), 12);
  assert.equal(calc('=BITRSHIFT(6,1)'), 3);
  assert.equal(calc('=BITLSHIFT(1,4)'), 16);
  assert.equal(calc('=BITRSHIFT(16,4)'), 1);
  assert.equal(calc('=BITRSHIFT(1,1)'), 0);
  assert.equal(calc('=BITLSHIFT(0,10)'), 0);
});

test('BITLSHIFT / BITRSHIFT: 負のシフトは逆方向、小数は切り捨て', () => {
  assert.equal(calc('=BITLSHIFT(6,-1)'), 3);
  assert.equal(calc('=BITRSHIFT(6,-1)'), 12);
  assert.equal(calc('=BITLSHIFT(5.9,1)'), 10); // 5 -> 10
  assert.equal(calc('=BITRSHIFT(5.9,1.9)'), 2); // 5 >> 1
});

test('BITLSHIFT / BITRSHIFT: 範囲外は #NUM!', () => {
  assert.equal(calc('=BITLSHIFT(1,47)'), 2 ** 47);
  assert.equal(ERROR_CODE(calc('=BITLSHIFT(1,48)')), '#NUM!'); // 2^48 は上限超え
  assert.equal(ERROR_CODE(calc('=BITLSHIFT(1,54)')), '#NUM!'); // シフト範囲外
  assert.equal(ERROR_CODE(calc('=BITRSHIFT(1,-54)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BITLSHIFT(-1,1)')), '#NUM!'); // 負の数
  assert.equal(ERROR_CODE(calc('=BITLSHIFT(2^48,1)')), '#NUM!'); // 入力が上限超え
});

// ---------------------------------------------------------------------------
// 複素数: 生成と表示
// ---------------------------------------------------------------------------

test('COMPLEX: 表示形式', () => {
  assert.equal(calc('=COMPLEX(3,4)'), '3+4i');
  assert.equal(calc('=COMPLEX(3,-4)'), '3-4i');
  assert.equal(calc('=COMPLEX(0,1)'), 'i');
  assert.equal(calc('=COMPLEX(0,-1)'), '-i');
  assert.equal(calc('=COMPLEX(0,4)'), '4i');
  assert.equal(calc('=COMPLEX(3,0)'), '3');
  assert.equal(calc('=COMPLEX(0,0)'), '0');
  assert.equal(calc('=COMPLEX(1,1,"j")'), '1+j');
  assert.equal(calc('=COMPLEX(1,1,"k")'), '1+k');
  assert.equal(ERROR_CODE(calc('=COMPLEX(1,1,"x")')), '#VALUE!');
});

test('IMREAL / IMAGINARY: 各形式', () => {
  assert.equal(calc('=IMREAL("3+4i")'), 3);
  assert.equal(calc('=IMAGINARY("3+4i")'), 4);
  assert.equal(calc('=IMREAL("4i")'), 0);
  assert.equal(calc('=IMAGINARY("4i")'), 4);
  assert.equal(calc('=IMREAL("3")'), 3);
  assert.equal(calc('=IMAGINARY("3")'), 0);
  assert.equal(calc('=IMREAL("-i")'), 0);
  assert.equal(calc('=IMAGINARY("-i")'), -1);
  assert.equal(calc('=IMAGINARY("3-4i")'), -4);
});

test('IMABS / IMARGUMENT', () => {
  near(calc('=IMABS("3+4i")'), 5);
  near(calc('=IMABS("5")'), 5);
  near(calc('=IMARGUMENT("3+4i")'), Math.atan2(4, 3));
  near(calc('=IMARGUMENT("-1")'), Math.PI);
  assert.equal(ERROR_CODE(calc('=IMARGUMENT("0")')), '#DIV/0!');
});

// ---------------------------------------------------------------------------
// 複素数: 四則演算
// ---------------------------------------------------------------------------

test('IMSUM / IMSUB', () => {
  assert.equal(calc('=IMSUM("3+4i","5-3i")'), '8+i');
  assert.equal(calc('=IMSUM("1+2i","3+4i","5+6i")'), '9+12i');
  assert.equal(calc('=IMSUM("3")'), '3');
  assert.equal(calc('=IMSUB("3+4i","1+2i")'), '2+2i');
  assert.equal(calc('=IMSUB("3+4i","3+4i")'), '0');
});

test('IMPRODUCT / IMDIV', () => {
  assert.equal(calc('=IMPRODUCT("3+4i","1+2i")'), '-5+10i');
  assert.equal(calc('=IMPRODUCT("1+2i","3+4i","5+6i")'), '-85+20i');
  assertComplex(calc('=IMDIV("3+4i","1+2i")'), 2.2, -0.4);
  assert.equal(calc('=IMDIV("4","2")'), '2');
  assert.equal(ERROR_CODE(calc('=IMDIV("1","0")')), '#NUM!');
});

// ---------------------------------------------------------------------------
// 複素数: べき乗・平方根・共役
// ---------------------------------------------------------------------------

test('IMPOWER / IMSQRT / IMCONJUGATE', () => {
  assert.equal(calc('=IMPOWER("1+i",2)'), '2i');
  assert.equal(calc('=IMPOWER("2",3)'), '8');
  assert.equal(calc('=IMPOWER("2",-1)'), '0.5');
  assertComplex(calc('=IMSQRT("3+4i")'), 2, 1);
  assertComplex(calc('=IMSQRT("1")'), 1, 0);
  assert.equal(calc('=IMCONJUGATE("3+4i")'), '3-4i');
  assert.equal(calc('=IMCONJUGATE("3-4i")'), '3+4i');
  assert.equal(calc('=IMCONJUGATE("4i")'), '-4i');
});

// ---------------------------------------------------------------------------
// 複素数: 指数・対数・三角関数
// ---------------------------------------------------------------------------

test('IMEXP / IMLN / IMLOG10 / IMLOG2', () => {
  assert.equal(calc('=IMEXP("0")'), '1');
  assertComplex(calc('=IMEXP("1")'), Math.E, 0);
  assert.equal(calc('=IMLN("1")'), '0');
  assert.equal(calc('=IMLN("2.718281828459045")'), '1');
  assert.equal(calc('=IMLOG10("100")'), '2');
  assert.equal(calc('=IMLOG2("8")'), '3');
  assert.equal(ERROR_CODE(calc('=IMLN("0")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMLOG10("0")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMLOG2("0")')), '#NUM!');
});

test('IMSIN / IMCOS', () => {
  assert.equal(calc('=IMSIN("0")'), '0');
  assert.equal(calc('=IMCOS("0")'), '1');
  assertComplex(calc('=IMSIN("i")'), 0, Math.sinh(1));
  assertComplex(calc('=IMCOS("i")'), Math.cosh(1), 0);
  assertComplex(calc('=IMSIN("1")'), Math.sin(1), 0);
});

// ---------------------------------------------------------------------------
// 複素数: 不正な入力
// ---------------------------------------------------------------------------

test('不正な複素数文字列は #NUM!', () => {
  assert.equal(ERROR_CODE(calc('=IMREAL("abc")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMAGINARY("1+2x")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMSUM("1+2i","xx")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMPOWER("1+bi",2)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMABS("")')), '#NUM!');
});
