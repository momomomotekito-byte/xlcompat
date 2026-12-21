#!/usr/bin/env node
/**
 * CLI 関数到達性の監査。
 *
 * 方針:
 *  - src/index.ts の FUNCTIONS (Map<string, FunctionImpl>) の全キーを列挙する
 *  - 各関数を `node bin/xlcompat.ts eval "<式>" --file <book.xlsx> --json` で子プロセス実行する
 *    (shell を介さず execFileSync('node', [...]) を使う)
 *  - 検証:
 *      * 終了コードが 0 または 1 (クラッシュではない)
 *      * stderr にスタックトレースが出ない
 *      * 終了コード 0 のとき JSON 出力が JSON.parse できる
 *      * `#NAME?` が返る関数は FAIL (関数名が CLI に届いていない)
 *  - 引数は関数ごとに最小のものを与え、決められない関数は `関数名()` で呼ぶ
 *
 * 実行: node scripts/cli-functions-audit.ts
 */

import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { FUNCTIONS, Workbook, writeXlsx } from '../src/index.ts';

const ROOT: string = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const BIN = 'bin/xlcompat.ts';

/**
 * 関数ごとの最小引数 (式の引数部分のみ)。
 * ここに無い関数は `関数名()` で呼ぶ。
 */
const ARGS: Readonly<Record<string, string>> = {
  // --- 数値・集計 ---
  SUM: '1,2',
  AVERAGE: '1,2,3',
  AVERAGEA: '1,2,3',
  AVERAGEIF: 'A1:A3,">1"',
  AVERAGEIFS: 'B1:B3,A1:A3,">1"',
  MIN: '1,2',
  MAX: '1,2',
  MINA: '1,2',
  MAXA: '1,2',
  MINIFS: 'B1:B3,A1:A3,">1"',
  MAXIFS: 'B1:B3,A1:A3,">1"',
  COUNT: '1,"a"',
  COUNTA: '1,"a"',
  COUNTBLANK: '""',
  COUNTIF: 'A1:A3,">1"',
  COUNTIFS: 'A1:A3,">1",B1:B3,"<30"',
  PRODUCT: '2,3',
  SUMSQ: '1,2',
  SUMPRODUCT: 'A1:A3,B1:B3',
  SUMIF: 'A1:A3,">1"',
  SUMIFS: 'B1:B3,A1:A3,">1"',
  SUMX2MY2: 'A1:A3,B1:B3',
  SUMX2PY2: 'A1:A3,B1:B3',
  SUMXMY2: 'A1:A3,B1:B3',
  SUBTOTAL: '9,1,2,3',
  AGGREGATE: '9,4,A1:A3',
  MEDIAN: '1,2,3',
  'MODE.SNGL': '1,2,2',
  'MODE.MULT': '1,2,2',
  LARGE: 'A1:A3,1',
  SMALL: 'A1:A3,1',
  'RANK.EQ': '2,A1:A3',
  'RANK.AVG': '2,A1:A3',
  'PERCENTILE.INC': 'A1:A3,0.5',
  'PERCENTILE.EXC': 'A1:A3,0.5',
  'QUARTILE.INC': 'A1:A3,1',
  'QUARTILE.EXC': 'A1:A3,2',
  'PERCENTRANK.INC': 'A1:A3,2',
  'PERCENTRANK.EXC': 'A1:A3,2',
  TRIMMEAN: 'A1:A3,0.2',
  GEOMEAN: '1,2,4',
  HARMEAN: '1,2,4',
  AVEDEV: '1,2,3',
  DEVSQ: '1,2,3',
  KURT: '1,2,3,4',
  SKEW: '1,2,3,4',
  'SKEW.P': '1,2,3,4',
  'STDEV.S': '1,2,3',
  'STDEV.P': '1,2,3',
  STDEVA: '1,2,3',
  STDEVPA: '1,2,3',
  'VAR.S': '1,2,3',
  'VAR.P': '1,2,3',
  VARA: '1,2,3',
  VARPA: '1,2,3',
  FREQUENCY: 'A1:A3,B1:B2',
  PROB: 'A1:A3,B1:B3,2',
  'BINOM.DIST': '2,4,0.5,FALSE',
  'BINOM.DIST.RANGE': '4,0.5,1,2',
  'BINOM.INV': '4,0.5,0.5',
  BINOMDIST: '2,4,0.5,FALSE',
  'NEGBINOM.DIST': '2,3,0.5,FALSE',
  NEGBINOMDIST: '2,3,0.5',
  'HYPGEOM.DIST': '1,3,4,10,FALSE',
  HYPGEOMDIST: '1,3,4,10',
  EXPONDIST: '1,2,FALSE',
  'EXPON.DIST': '1,2,FALSE',
  POISSON: '2,3,FALSE',
  'POISSON.DIST': '2,3,FALSE',
  'CHISQ.DIST': '3,2,FALSE',
  'CHISQ.DIST.RT': '3,2',
  'CHISQ.INV': '0.5,2',
  'CHISQ.INV.RT': '0.5,2',
  'CHISQ.TEST': 'A1:A3,B1:B3',
  CHIDIST: '3,2',
  CHIINV: '0.5,2',
  'F.DIST': '1,2,3,FALSE',
  'F.DIST.RT': '1,2,3',
  'F.INV': '0.5,2,3',
  'F.INV.RT': '0.5,2,3',
  'F.TEST': 'A1:A3,B1:B3',
  FDIST: '1,2,3',
  FINV: '0.5,2,3',
  'GAMMA.DIST': '2,2,1,FALSE',
  'GAMMA.INV': '0.5,2,1',
  GAMMADIST: '2,2,1,FALSE',
  GAMMAINV: '0.5,2,1',
  GAMMALN: '2',
  'GAMMALN.PRECISE': '2',
  'LOGNORM.DIST': '1,0,1,FALSE',
  'LOGNORM.INV': '0.5,0,1',
  LOGNORMDIST: '1,0,1',
  LOGINV: '0.5,0,1',
  'NORM.DIST': '1,0,1,TRUE',
  'NORM.INV': '0.5,0,1',
  'NORM.S.DIST': '1,TRUE',
  'NORM.S.INV': '0.5',
  NORMDIST: '1,0,1,TRUE',
  NORMINV: '0.5,0,1',
  NORMSDIST: '1',
  NORMSINV: '0.5',
  'T.DIST': '1,3,TRUE',
  'T.DIST.2T': '1,3',
  'T.DIST.RT': '1,3',
  'T.INV': '0.5,3',
  'T.INV.2T': '0.5,3',
  'T.TEST': 'A1:A3,B1:B3,2,1',
  TDIST: '1,3,1',
  TINV: '0.5,3',
  'WEIBULL.DIST': '1,2,3,TRUE',
  WEIBULL: '1,2,3,TRUE',
  'BETA.DIST': '0.5,2,3,TRUE',
  'BETA.INV': '0.5,2,3',
  BETADIST: '0.5,2,3',
  BETAINV: '0.5,2,3',
  'CONFIDENCE.NORM': '0.05,1,10',
  'CONFIDENCE.T': '0.05,1,10',
  CONFIDENCE: '0.05,1,10',
  'Z.TEST': 'A1:A3,2',
  STANDARDIZE: '5,2,3',
  GAUSS: '1',
  PHI: '1',
  FISHER: '0.5',
  FISHERINV: '0.5',
  'CORREL': 'A1:A3,B1:B3',
  COVARIANCE: 'A1:A3,B1:B3',
  'COVARIANCE.P': 'A1:A3,B1:B3',
  'COVARIANCE.S': 'A1:A3,B1:B3',
  PEARSON: 'A1:A3,B1:B3',
  RSQ: 'B1:B3,A1:A3',
  SLOPE: 'B1:B3,A1:A3',
  INTERCEPT: 'B1:B3,A1:A3',
  STEYX: 'B1:B3,A1:A3',
  // --- 論理 ---
  IF: 'TRUE,1,2',
  AND: 'TRUE,TRUE',
  OR: 'TRUE,FALSE',
  NOT: 'TRUE',
  XOR: 'TRUE,FALSE',
  IFS: 'TRUE,1',
  IFERROR: '1/0,"x"',
  IFNA: 'NA(),"x"',
  SWITCH: '1,1,"a","b"',
  TRUE: '',
  FALSE: '',
  // --- テキスト ---
  LEFT: '"hello",2',
  LEFTB: '"hello",2',
  RIGHT: '"hello",2',
  RIGHTB: '"hello",2',
  MID: '"hello",2,3',
  MIDB: '"hello",2,3',
  LEN: '"hello"',
  LENB: '"hello"',
  LOWER: '"HeLLo"',
  UPPER: '"hello"',
  PROPER: '"hello world"',
  TRIM: '"  a  b  "',
  REPT: '"ab",2',
  CONCAT: '"a","b"',
  CONCATENATE: '"a","b"',
  TEXTJOIN: '"-",TRUE,"a","b"',
  SUBSTITUTE: '"a-b-c","-","+"',
  REPLACE: '"hello",2,3,"X"',
  REPLACEB: '"hello",2,3,"X"',
  FIND: '"l","hello"',
  FINDB: '"l","hello"',
  SEARCH: '"L","hello"',
  SEARCHB: '"L","hello"',
  EXACT: '"a","a"',
  CHAR: '65',
  UNICHAR: '65',
  CODE: '"A"',
  UNICODE: '"A"',
  VALUE: '"123"',
  TEXT: '1234.5,"#,##0.00"',
  DOLLAR: '1234.5',
  FIXED: '1234.5,1',
  NUMBERVALUE: '"1,234.5"',
  NUMBERSTRING: '123,1',
  CLEAN: '"a"',
  T: '"a"',
  N: '1',
  ARRAYTOTEXT: 'A1:A3',
  VALUETOTEXT: '1',
  ASC: '"abc"',
  DBCS: '"abc"',
  JIS: '"abc"',
  PHONETIC: '"abc"',
  ENCODEURL: '"a b"',
  BAHTTEXT: '123',
  YEN: '1234',
  ROMAN: '4',
  ARABIC: '"IV"',
  // --- ルックアップ・参照 ---
  VLOOKUP: '2,A1:C3,2,FALSE',
  HLOOKUP: '10,A1:C3,1,FALSE',
  XLOOKUP: '2,A1:A3,B1:B3',
  XMATCH: '2,A1:A3',
  MATCH: '2,A1:A3,0',
  INDEX: 'A1:C3,2,2',
  LOOKUP: '2,A1:A3,B1:B3',
  CHOOSE: '1,"a","b"',
  OFFSET: 'A1,1,1',
  ROW: 'A2',
  COLUMN: 'B1',
  ROWS: 'A1:C3',
  COLUMNS: 'A1:C3',
  ADDRESS: '1,1',
  AREAS: 'A1:C3',
  SHEET: '',
  SHEETS: '',
  CELL: '"address",A1',
  INFO: '"numfile"',
  TYPE: '1',
  ISBLANK: 'A4',
  ISERR: 'NA()',
  ISERROR: 'NA()',
  ISEVEN: '2',
  ISODD: '3',
  ISFORMULA: 'A1',
  ISLOGICAL: 'TRUE',
  ISNA: 'NA()',
  ISNONTEXT: '1',
  ISNUMBER: '1',
  ISREF: 'A1',
  ISTEXT: '"a"',
  ISOMITTED: '1',
  HYPERLINK: '"https://example.com","example"',
  // --- 動的配列 ---
  FILTER: 'A1:A3,A1:A3>1',
  SORT: 'A1:A3',
  SORTBY: 'A1:A3,B1:B3',
  UNIQUE: 'A1:A3',
  SEQUENCE: '2,2',
  TAKE: 'A1:C3,2',
  DROP: 'A1:C3,1',
  HSTACK: 'A1:A2,B1:B2',
  VSTACK: 'A1:B1,A2:B2',
  TRANSPOSE: 'A1:B2',
  EXPAND: 'A1:A2,2,2',
  TOCOL: 'A1:B2',
  TOROW: 'A1:B2',
  WRAPCOLS: 'A1:A3,2',
  WRAPROWS: 'A1:A3,2',
  CHOOSECOLS: 'A1:C3,1,3',
  CHOOSEROWS: 'A1:C3,1,3',
  RANDARRAY: '2,2',
  MUNIT: '2',
  // --- 行列 ---
  MDETERM: 'A1:B2',
  MINVERSE: 'A1:B2',
  MMULT: 'A1:B2,B1:A2',
  // --- 日付 ---
  DATE: '2024,1,15',
  TODAY: '',
  NOW: '',
  YEAR: 'DATE(2024,1,15)',
  MONTH: 'DATE(2024,1,15)',
  DAY: 'DATE(2024,1,15)',
  HOUR: 'TIME(12,30,0)',
  MINUTE: 'TIME(12,30,0)',
  SECOND: 'TIME(12,30,45)',
  TIME: '12,30,0',
  EDATE: 'DATE(2024,1,31),1',
  EOMONTH: 'DATE(2024,1,15),0',
  WORKDAY: 'DATE(2024,1,15),5',
  'WORKDAY.INTL': 'DATE(2024,1,15),5,1',
  NETWORKDAYS: 'DATE(2024,1,1),DATE(2024,1,31)',
  'NETWORKDAYS.INTL': 'DATE(2024,1,1),DATE(2024,1,31),1',
  WEEKDAY: 'DATE(2024,1,15)',
  WEEKNUM: 'DATE(2024,1,15)',
  ISOWEEKNUM: 'DATE(2024,1,15)',
  DATEDIF: 'DATE(2024,1,1),DATE(2024,3,15),"D"',
  DAYS: 'DATE(2024,3,15),DATE(2024,1,1)',
  DAYS360: 'DATE(2024,1,1),DATE(2024,3,15)',
  DATEVALUE: '"2024-01-15"',
  TIMEVALUE: '"12:30:00"',
  YEARFRAC: 'DATE(2024,1,1),DATE(2024,7,1)',
  // --- 財務 ---
  PMT: '0.05/12,60,10000',
  FV: '0.05/12,60,-100',
  PV: '0.05/12,60,-100',
  NPER: '0.05/12,-100,10000',
  RATE: '60,-100,10000',
  IPMT: '0.05/12,1,60,10000',
  PPMT: '0.05/12,1,60,10000',
  CUMIPMT: '0.05/12,60,10000,1,12,0',
  CUMPRINC: '0.05/12,60,10000,1,12,0',
  NPV: '0.1,-100,50,60',
  IRR: 'A1:A3',
  MIRR: 'A1:A3,0.1,0.1',
  XIRR: 'A1:A3,A1:A3',
  XNPV: '0.1,A1:A3,A1:A3',
  FVSCHEDULE: '100,A1:A3',
  EFFECT: '0.1,12',
  NOMINAL: '0.1,12',
  PDURATION: '0.1,1000,2000',
  RRI: '10,1000,2000',
  SLN: '1000,100,5',
  SYD: '1000,100,5,1',
  VDB: '1000,100,5,1,2',
  DISC: 'DATE(2024,1,1),DATE(2025,1,1),95,100',
  INTRATE: 'DATE(2024,1,1),DATE(2025,1,1),95,100',
  RECEIVED: 'DATE(2024,1,1),DATE(2025,1,1),95,100',
  PRICE: 'DATE(2024,1,1),DATE(2029,1,1),0.05,0.06,100,2',
  YIELD: 'DATE(2024,1,1),DATE(2029,1,1),0.05,95,100,2',
  DURATION: 'DATE(2024,1,1),DATE(2029,1,1),0.05,0.06,2',
  MDURATION: 'DATE(2024,1,1),DATE(2029,1,1),0.05,0.06,2',
  TBILLEQ: 'DATE(2024,1,1),DATE(2024,7,1),0.04',
  TBILLPRICE: 'DATE(2024,1,1),DATE(2024,7,1),0.04',
  TBILLYIELD: 'DATE(2024,1,1),DATE(2024,7,1),99',
  COUPDAYBS: 'DATE(2024,1,1),DATE(2029,1,1),2',
  COUPDAYS: 'DATE(2024,1,1),DATE(2029,1,1),2',
  COUPDAYSNC: 'DATE(2024,1,1),DATE(2029,1,1),2',
  COUPNCD: 'DATE(2024,1,1),DATE(2029,1,1),2',
  COUPNUM: 'DATE(2024,1,1),DATE(2029,1,1),2',
  COUPPCD: 'DATE(2024,1,1),DATE(2029,1,1),2',
  ACCRINT: 'DATE(2024,1,1),DATE(2029,1,1),0.05,100,2',
  ACCRINTM: 'DATE(2024,1,1),DATE(2024,7,1),0.05,100',
  AMORDEGRC: '1000,DATE(2024,1,1),DATE(2029,1,1),100,1,0.2',
  AMORLINC: '1000,DATE(2024,1,1),DATE(2029,1,1),100,1,0.2',
  ODDFPRICE: 'DATE(2024,1,1),DATE(2024,6,1),DATE(2029,1,1),0.05,0.06,100,2',
  ODDFYIELD: 'DATE(2024,1,1),DATE(2024,6,1),DATE(2029,1,1),0.05,95,100,2',
  ODDLPRICE: 'DATE(2024,1,1),DATE(2029,1,1),DATE(2029,3,1),0.05,0.06,100,2',
  ODDLYIELD: 'DATE(2024,1,1),DATE(2029,1,1),DATE(2029,3,1),0.05,95,100,2',
  YIELDDISC: 'DATE(2024,1,1),DATE(2025,1,1),95,100',
  YIELDMAT: 'DATE(2024,1,1),DATE(2025,1,1),DATE(2024,1,1),0.05,100',
  ISPMT: '0.05/12,1,60,10000',
  // --- 工学・基数変換 ---
  BIN2DEC: '"101"',
  BIN2HEX: '"101"',
  BIN2OCT: '"101"',
  DEC2BIN: '5',
  DEC2HEX: '255',
  DEC2OCT: '8',
  HEX2BIN: '"A"',
  HEX2DEC: '"FF"',
  HEX2OCT: '"A"',
  OCT2BIN: '"7"',
  OCT2DEC: '"17"',
  OCT2HEX: '"17"',
  DECIMAL: '"FF",16',
  BASE: '255,16',
  BITAND: '5,3',
  BITOR: '5,3',
  BITXOR: '5,3',
  BITLSHIFT: '5,1',
  BITRSHIFT: '5,1',
  DELTA: '1,1',
  GESTEP: '1,0.5',
  ERF: '1',
  'ERF.PRECISE': '1',
  ERFC: '1',
  'ERFC.PRECISE': '1',
  BESSELI: '1,0',
  BESSELJ: '1,0',
  BESSELK: '1,0',
  BESSELY: '1,0',
  COMPLEX: '1,2',
  IMABS: '"1+2i"',
  IMAGINARY: '"1+2i"',
  IMARGUMENT: '"1+2i"',
  IMCONJUGATE: '"1+2i"',
  IMCOS: '"1+2i"',
  IMCOSH: '"1+2i"',
  IMCOT: '"1+2i"',
  IMCSC: '"1+2i"',
  IMCSCH: '"1+2i"',
  IMDIV: '"1+2i","1-i"',
  IMEXP: '"1+2i"',
  IMLN: '"1+2i"',
  IMLOG: '"1+2i",2',
  IMLOG10: '"1+2i"',
  IMLOG2: '"1+2i"',
  IMPOWER: '"1+2i",2',
  IMPRODUCT: '"1+2i","1-i"',
  IMREAL: '"1+2i"',
  IMSEC: '"1+2i"',
  IMSECH: '"1+2i"',
  IMSIN: '"1+2i"',
  IMSINH: '"1+2i"',
  IMSQRT: '"1+2i"',
  IMSUB: '"1+2i","1-i"',
  IMSUM: '"1+2i","1-i"',
  IMTAN: '"1+2i"',
  // --- 数学・三角 ---
  ABS: '-1',
  ACOS: '0.5',
  ACOSH: '2',
  ASIN: '0.5',
  ASINH: '1',
  ATAN: '1',
  ATAN2: '1,1',
  ATANH: '0.5',
  CEILING: '4.3,2',
  'CEILING.MATH': '4.3',
  'CEILING.PRECISE': '4.3',
  FLOOR: '4.3,2',
  'FLOOR.MATH': '4.3',
  'FLOOR.PRECISE': '4.3',
  'ISO.CEILING': '4.3',
  COS: '0',
  COSH: '1',
  COT: '1',
  COTH: '1',
  CSC: '1',
  CSCH: '1',
  SEC: '1',
  SECH: '1',
  SIN: '0',
  SINH: '1',
  TAN: '0',
  TANH: '1',
  DEGREES: 'PI()',
  RADIANS: '180',
  EXP: '1',
  LN: 'EXP(1)',
  LOG: '8,2',
  LOG10: '100',
  POWER: '2,10',
  SQRT: '9',
  SQRTPI: '1',
  FACT: '5',
  FACTDOUBLE: '5',
  COMBIN: '5,2',
  COMBINA: '5,2',
  GCD: '12,18',
  LCM: '4,6',
  MULTINOMIAL: '2,3',
  PERMUT: '5,2',
  PERMUTATIONA: '5,2',
  QUOTIENT: '7,2',
  MOD: '7,2',
  MROUND: '7,2',
  ROUND: '2.567,2',
  ROUNDDOWN: '2.567,2',
  ROUNDUP: '2.567,2',
  TRUNC: '2.567,2',
  INT: '2.567',
  SIGN: '-5',
  PI: '',
  RAND: '',
  RANDBETWEEN: '1,10',
  SERIESSUM: '1,1,1,A1:A3',
  CONVERT: '1,"m","cm"',
  // --- データベース ---
  DAVERAGE: 'A1:C3,"B",A1:A2',
  DCOUNT: 'A1:C3,"B",A1:A2',
  DCOUNTA: 'A1:C3,"B",A1:A2',
  DGET: 'A1:C3,"B",A1:A2',
  DMAX: 'A1:C3,"B",A1:A2',
  DMIN: 'A1:C3,"B",A1:A2',
  DPRODUCT: 'A1:C3,"B",A1:A2',
  DSUM: 'A1:C3,"B",A1:A2',
  // --- 集計・グループ ---
  GROUPBY: 'A1:A3,B1:B3,SUM',
  PIVOTBY: 'A1:A3,B1:B3,SUM',
  // --- 予測・回帰 ---
  FORECAST: '1,A1:A3,B1:B3',
  'FORECAST.LINEAR': '1,A1:A3,B1:B3',
  'FORECAST.ETS': '4,B1:B3,A1:A3',
  'FORECAST.ETS.CONFINT': '4,B1:B3,A1:A3',
  'FORECAST.ETS.SEASONALITY': 'B1:B3,A1:A3',
  'FORECAST.ETS.STAT': 'B1:B3,A1:A3,1',
  GROWTH: 'B1:B3,A1:A3',
  TREND: 'B1:B3,A1:A3',
  LINEST: 'B1:B3,A1:A3',
  LOGEST: 'B1:B3,A1:A3',
};

interface RunResult {
  status: number | null;
  stdout: string;
  stderr: string;
}

/** shell を介さず `node bin/xlcompat.ts eval ...` を実行する。 */
function runEval(formula: string, bookPath: string): RunResult {
  try {
    const stdout = execFileSync('node', [BIN, 'eval', formula, '--file', bookPath, '--json'], {
      cwd: ROOT,
      encoding: 'utf8',
      timeout: 60_000,
      windowsHide: true,
    });
    return { status: 0, stdout, stderr: '' };
  } catch (error) {
    const err = error as {
      status?: number | null;
      stdout?: string;
      stderr?: string;
      message?: string;
    };
    return {
      status: err.status ?? null,
      stdout: err.stdout ?? '',
      stderr: err.stderr ?? err.message ?? '',
    };
  }
}

/** stderr にスタックトレースらしき行があるか。 */
function hasStackTrace(stderr: string): boolean {
  return /^\s+at\s+\S+/m.test(stderr) || /\bERR_[A-Z_]+\b/.test(stderr);
}

/** JSON 値のどこかに #NAME? が含まれるか。 */
function containsNameError(value: unknown): boolean {
  if (value === '#NAME?') return true;
  if (Array.isArray(value)) return value.some(containsNameError);
  if (value !== null && typeof value === 'object') {
    const record = value as Record<string, unknown>;
    if (record.error === '#NAME?') return true;
    return Object.values(record).some(containsNameError);
  }
  return false;
}

/** 1 件を検証し、合格なら null、不合格なら理由を返す。 */
function checkFunction(name: string, result: RunResult): string | null {
  if (result.status !== 0 && result.status !== 1) {
    return `crash: exit=${String(result.status)}`;
  }
  if (hasStackTrace(result.stderr)) {
    const first = result.stderr.trim().split(/\r?\n/)[0] ?? '';
    return `stack trace in stderr: ${first}`;
  }
  if (result.status === 0) {
    const text = result.stdout.trim();
    let parsed: unknown;
    try {
      parsed = JSON.parse(text);
    } catch {
      return `invalid JSON output: ${JSON.stringify(text.slice(0, 120))}`;
    }
    if (containsNameError(parsed)) {
      return '#NAME? returned (function not reachable from CLI)';
    }
  }
  return null;
}

function main(): void {
  const names = [...FUNCTIONS.keys()].sort();
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-cli-functions-audit-'));
  const bookPath = join(dir, 'book.xlsx');

  // 参照系関数用の最小ワークブック
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 3);
  sheet.set('B1', 10);
  sheet.set('B2', 20);
  sheet.set('B3', 30);
  sheet.set('C1', 'apple');
  sheet.set('C2', 'banana');
  sheet.set('C3', 'cherry');
  writeXlsx(workbook, bookPath);

  const failures: { name: string; reason: string }[] = [];
  try {
    for (const name of names) {
      const args = ARGS[name] ?? '';
      const formula = `=${name}(${args})`;
      const reason = checkFunction(name, runEval(formula, bookPath));
      if (reason === null) {
        console.log(`PASS ${name}`);
      } else {
        console.log(`FAIL ${name}: ${reason}`);
        failures.push({ name, reason });
      }
    }
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }

  const pass = names.length - failures.length;
  console.log(`functions: ${names.length}, pass: ${pass}, fail: ${failures.length}`);
  process.exitCode = failures.length === 0 ? 0 : 1;
}

main();
