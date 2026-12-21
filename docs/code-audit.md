# Code quality audit report (src/)

Scope: 76 files under `xlcompat/src/**/*.ts` (including 34 function modules)
Date: 2026-12-20
Updated: 2026-12-21 - the repository has grown since the audit; the counts below are from the audit date unless marked otherwise.
Method: mechanically scanned every .ts (export/import/reference counts, syntax parsing of catch bodies, normalized hash comparison of function bodies, pattern search) and then actually read the major files in full, and the surroundings of each finding for the rest. Line numbers are the physical lines in the actual files.
Reference: the current suite has 1,275 tests (`npm test`: 1,269 pass / 4 skipped / 2 todo / 0 fail). The items below are therefore "debt that remains under the assumption that the current tests pass".

> Resolved since the audit: the uncapped range expansion in `src/deps.ts` now has `MAX_CELLS = 100_000` (finding 8 and Top-10 item 1), and `src/value.ts` no longer has the identical `#NUM!` branches in the reported form (Top-10 item 2).

## Summary

| # | Category | Count | Severity |
|---|---|---|---|
| 1 | Unused exports, functions and variables | 108 exports (1 truly unused) + 5 non-export locals | Low |
| 2 | Unused imports | 0 | - |
| 3 | Suspicious type casts | `as unknown as` 11 / `as any` 0 / non-null assertions 464 (whole repo) | Medium |
| 4 | Swallowed catches | 13 (11 intentional fallback, 1 silent, 1 undecided) | Low-Medium |
| 5 | TODO / FIXME / XXX / HACK | 0 | - |
| 6 | console.log / console.error | 0 | - |
| 7 | Duplicated code | 68 function pairs with identical bodies, 111 same-name groups | Medium |
| 8 | Performance concerns | 8 major (+ 20 minor) | Medium-High |
| 9 | Potential bugs | 9 | Medium |
| 10 | Untested exports | 141 symbols (about 42 types/classes) | Low-Medium |

Note: in row 1, "not imported by another file" was counted across the whole repo (src/test/oracle/scripts/bin/bench). Many are registered in the same file's `*_FUNCTIONS` registry and do work; they are unused only in the sense that `export` is unnecessary.


## 1. Unused exports, functions and variables

### 1-1. Not referenced from anywhere (truly dead) — Severity: low

| Location | Name | Evidence |
|---|---|---|
| `src/evaluator.ts:756` | `makeError()` | 0 references other than the declaration in the whole repo. It is a wrapper that only does `return code;`, and every caller handles `ERR.*` or `XlError` directly. |

`src/index.ts:102 recalcWorkbook` is not referenced from src/test/oracle, but it is referenced from `bin/` or `scripts/`, so it is not "dead" (it is intentional as a public API).

### 1-2. Exports not imported by other files (108) — Severity: low

All of them (except makeError) are used inside their declaring file. The typical case is "the function body is registered in a registry, so `export` is unnecessary". Decide whether to drop `export` or, conversely, add tests that treat them as public API.

- `src/csv.ts`: 22 ParseCsvOptions, 27 ToCsvOptions
- `src/evaluator.ts`: 756 makeError
- `src/export.ts`: 16 ToHtmlOptions, 23 ToJsonOptions
- `src/export2.ts`: 19 ToMarkdownOptions, 24 ToTsvOptions
- `src/functions/array.ts`: 263 TOCOL, 271 TOROW, 301 CHOOSEROWS
- `src/functions/criteria.ts`: 285 AVERAGEIFS
- `src/functions/date3.ts`: 124 WORKDAY_INTL, 147 NETWORKDAYS_INTL
- `src/functions/dist.ts`: 251 NORM_S_DIST, 259 NORM_S_INV, 269 NORM_DIST, 283 NORM_INV, 301 EXPON_DIST, 312 POISSON_DIST, 330 BINOM_DIST, 355 BINOM_INV
- `src/functions/dist2.ts`: 281 BETA_DIST, 307 BETA_INV, 333 CHISQ_DIST, 349 CHISQ_INV, 359 CHISQ_DIST_RT, 376 F_DIST, 398 F_INV, 419 T_DIST, 437 T_INV, 450 T_DIST_2T, 459 T_INV_2T, 474 GAMMA_DIST, 492 GAMMA_INV, 518 HYPGEOM_DIST, 553 LOGNORM_DIST, 571 LOGNORM_INV, 626 NEGBINOM_DIST, 658 WEIBULL_DIST, 678 BINOM_DIST_RANGE, 700 CONFIDENCE_NORM, 712 CONFIDENCE_T
- `src/functions/eng.ts`: 449 DELTA, 457 GESTEP
- `src/functions/financial.ts`: 492 ERROR_TYPE
- `src/functions/forecast.ts`: 453 FORECAST_ETS, 471 FORECAST_ETS_SEASONALITY, 488 FORECAST_ETS_CONFINT, 511 FORECAST_ETS_STAT
- `src/functions/logic.ts`: 46 XOR, 52 NOT, 69 TRUE_FN, 70 FALSE_FN
- `src/functions/lookup.ts`: 120 HLOOKUP
- `src/functions/math.ts`: 103 SIGN, 113 TRUNC
- `src/functions/math2.ts`: 239 COVARIANCE_P, 246 COVARIANCE_S, 268 FORECAST_LINEAR, 486 CEILING_MATH, 501 FLOOR_MATH
- `src/functions/math3.ts`: 250 CEILING_PRECISE, 252 ISO_CEILING, 255 FLOOR_PRECISE
- `src/functions/stats.ts`: 87 MODE_SNGL, 104 STDEV_S, 111 STDEV_P, 118 VAR_S, 124 VAR_P, 146 RANK_EQ, 161 PERCENTILE_INC, 170 QUARTILE_INC
- `src/functions/stats2.ts`: 322 MODE_MULT, 391 Z_TEST, 416 RANK_AVG, 435 PERCENTILE_EXC, 443 QUARTILE_EXC, 451 PERCENTRANK_INC
- `src/functions/stats3.ts`: 689 F_TEST, 707 T_TEST, 771 CHISQ_TEST, 803 SKEW_P
- `src/functions/stats4.ts`: 55 PERCENTRANK_EXC
- `src/functions/stats5.ts`: 198 F_DIST_RT, 209 F_INV_RT, 233 T_DIST_RT, 247 CHISQ_INV_RT, 261 GAMMALN_PRECISE
- `src/functions/text.ts`: 33 RIGHT, 57 LOWER, 67 REPT, 87 CONCAT, 89 TEXTJOIN, 107 SUBSTITUTE, 133 FIND, 144 SEARCH
- `src/functions/text3.ts`: 350 BAHTTEXT
- `src/parser.ts`: 33 ParseError
- `src/pivot.ts`: 25 PivotAggregate, 44 PivotOptions
- `src/tokenizer.ts`: 14 TokenType, 35 TokenizeError
- `src/workbook.ts`: 19 ImageAnchor, 37 ShapeAnchor
- `src/xls-reader.ts`: 387 XlsReadResult
- `src/xlsb.ts`: 195 XlsbSheetMeta, 330 XlsbWorkbook
- `src/xlsx.ts`: 80 XmlNode

### 1-3. Unused non-export locals — Severity: low

| Location | Name | Note |
|---|---|---|
| `src/functions/eng3.ts:429` | `cMul()` | An identical implementation exists at `eng2.ts:273`; the eng3 copy is completely unused. |
| `src/functions/financial2.ts:43` | `DAY_MS` | The constant is not used. |
| `src/functions/financial2.ts:44` | `EPOCH_UTC` | Same as above. |
| `src/functions/text.ts:172` | `formatNumber()` | The hand-written number formatting is dead (the same-named function in `format.ts` is the real one). |
| `src/signature.ts:58` | `escapeXmlText()` | Not used in signature XML generation. |

---

## 2. Unused imports

None (0). Under `verbatimModuleSyntax`, every import, including `import type`, is referenced. The first mechanical scan reported 54, but those were false positives caused by failing to parse the `type X` form.

---

## 3. Suspicious type casts

`as any`: 0. `as unknown as`: 11. Non-null assertions (`!`): 464 across src.

### `as unknown as` (Severity: medium)

| Location | Content | Assessment |
|---|---|---|
| `src/evaluator.ts:749` | `} as unknown as Sheet` | A read-only Proxy of `Sheet`. `set` etc. throw at runtime, but the type is a complete `Sheet`, so calling any method other than `formulaEntries` causes a runtime error. The interface should be smaller (`Pick<Sheet,...>`). |
| `src/xlsx-stream-writer.ts:166` | `stream as unknown as DeflateInternals` | Depends on Node's `zlib` private fields `_handle` / `_writeState`. There is an existence check at line 167 below, but a Node update could break it. |
| `src/functions/dist.ts:467, 488, 497, 510, 535` | `out as unknown as ExcelValue` | A hole for squeezing `ExcelValue[][]` (an array) into the scalar type `ExcelValue`. The root cause is the design where the return type is `ExcelValue`; the proper fix is to include arrays in `FunctionImpl`'s return type. |
| `src/functions/math3.ts:305` | same as above | same as above |
| `src/functions/stats2.ts:332, 352` | same as above | same as above |
| `src/functions/stats3.ts:51` | `m as unknown as ExcelValue` | same as above |

### Files with many non-null assertions (Severity: medium)

Since `noUncheckedIndexedAccess` is enabled, many are legitimate, but a high density means places where bounds checks are not guaranteed by the type:

`forecast.ts` 62, `format.ts` 35, `stats2.ts` 34, `stats3.ts` 29, `matrix.ts` 25, `evaluator.ts` 20, `stats4.ts` 17, `math2.ts` 13, `xls-reader.ts` 13, `pdf-export-ja.ts` 12, `stats.ts` 11, `date4.ts` 10, `eng3.ts` 10, `text3.ts` 10, `pivot.ts` 9 …

In particular, those read as evidence on site:
- `src/xlsx-stream-writer.ts:203-204, 215-218`: `this.handle!` / `this.state!` / `state[0]!`. Safe because of the guards at lines 176 and 188, but `run()` itself has no guard and depends on the caller.
- `src/parser.ts:67, 71`: `this.tokens[this.pos]!`. Assumes the token sequence always ends with `eof`. `next()` returns `undefined` if called after eof has been returned, but its type is `Token`.
- `src/pdf-export-ja.ts:341-345`: `tables.get('head')!` etc. Safe because the required tables are validated at lines 337-339. `tables.get(tag)!` at `pdf-export-ja.ts:244` depends on the caller's `tags`.

---

## 4. Swallowed catches

There are 13 catches in total. There is no empty `catch {}`, but the following "discard the error and continue".

| Location | Content | Severity / Assessment |
|---|---|---|
| `src/xlsb.ts:84-88` | Silently turns a `parseRecords(buf,'msb')` failure into `primary=[]`. **The only catch without even a comment**. | Medium / the failure reason disappears. At least a reason comment or debug info should be kept. |
| `src/xlsb.ts:93-95` | low-bit fallback failure. | Low / intentional (commented). |
| `src/xlsb.ts:320-322` | Swallows per-cell-record exceptions and moves to the next cell. | Low / intentional. Broken cells are silently dropped. |
| `src/ods.ts:329-331` | Ignores a broken settings.xml and assumes the 1900 system. | Low / intentional (commented). |
| `src/signature.ts:180-182` | Uses the raw segment when `decodeURIComponent` fails. | Low / reasonable. |
| `src/signature.ts:488-490` | An exception during signature verification becomes `false`. | Low / reasonable (verification is fail-closed). |
| `src/xls-reader.ts:515-518` | Keeps the hex string when formula token restoration fails. | Low / intentional (commented). |
| `src/xls-writer.ts:437-439` | When converting a formula to PTG fails, writes only the value without the formula. | Low / reasonable. |
| `src/xlsx-writer.ts:1140-1142` | `undefined` when parseRef of a table range fails. | Low / reasonable. |
| `src/pivot.ts:366-368` | `undefined` for broken pivotTable XML. | Low / reasonable. |
| `src/table.ts:51-53` | `undefined` when parsing the reference range fails. | Low / reasonable. |
| `src/export2.ts:171-173` | On tokenize failure, skips R1C1 conversion and keeps the raw formula. | Low / reasonable. |
| `src/xlsx-stream.ts:134` | `catch (err)` actually uses the error (rethrow etc.). | - / not a swallow. |

---

## 5. TODO / FIXME / XXX / HACK comments

0. No such strings under src (there are 987 lines of Japanese comments, but no pending markers).

## 6. console.log / console.error

0. No debug output is left in library code.

---

## 7. Duplicated code

Normalizing function bodies (stripping comments and whitespace) and comparing them gives **68 pairs with byte-identical bodies** and **111 groups of same-named functions**. The riskiest type is "the same math function copied into several files and fixed in only one".

### Representative examples (Severity: medium)

| Function | Copies / implementations | Location |
|---|---|---|
| `erf` | 5 / 3 | `functions/dist.ts:73`, `functions/dist2.ts:585`, `functions/eng3.ts:74`, `functions/math3.ts:87`, `functions/text4.ts:250` |
| `lgamma` | 5 / 3 | `functions/dist.ts:184`, `functions/dist2.ts:60`, `functions/stats3.ts:565`, `functions/stats5.ts:43`, `functions/text4.ts:348` |
| `gammaP` / `gammaQcf` / `betaCf` / `betaI` | 4 each / 2 | `dist2.ts`, `stats3.ts`, `stats5.ts`, `text4.ts` |
| `normalInvApprox` | 3 / 1 | `dist.ts:126`, `dist2.ts:204`, `text4.ts:293` |
| `binomPmf` | 3 / 1 | `dist.ts:209`, `dist2.ts:264`, `text4.ts:482` |
| `crc32` | 5 / 2 | `ods-writer.ts:39`, `xlsb-writer.ts:211`, `xlsx-stream-writer.ts:59`, `xlsx-writer.ts:51`, `xps-export.ts:73` |
| `buildZip` | 5 / 3 | `ods-writer.ts:61`, `signature.ts:291`, `xlsb-writer.ts:227`, `xlsx-writer.ts:71`, `xps-export.ts:89` |
| `escapeXml` | 7 / 4 | `chart.ts:161`, `export2.ts:139`, `ods-writer.ts:133`, `sheet-extras-writer.ts:58`, `xlsx-stream-writer.ts:245`, `xlsx-writer.ts:142`, `xps-export.ts:159` |
| `childElements` / `collectElements` / `textContent` | 8 / 6 / 5 | `chart.ts`, `extras.ts`, `ods.ts`, `pivot.ts`, `signature.ts`, `styles.ts`, `xlsx-stream.ts`, `xlsx.ts`, `functions/stats4.ts` |
| `intArg` / `numArg` / `scalar` / `textArg` / `boolArg` | 9 / 17 / 10 / 6 / 6 | Almost all functions files |
| `cellKey` | 2 / 2 | `deps.ts:51` (no normalization) vs `recalc-order.ts:42` (with normalization) |
| `normalizeRef` | 3 / 2 | `sheet.ts:33` (with a fast path) vs `deps.ts:46`, `recalc-order.ts:37` |
| `days360` / `daysInMonth` / `dateArg` / `basisArg` | 2–4 | Nearly identical copies in `financial2.ts` and `financial3.ts` |

Recommendation: consolidate into `src/internal/numeric.ts` (argument conversion), `src/internal/xml.ts` (XML helpers), `src/internal/stats.ts` (erf/lgamma/gamma/beta), `src/internal/zip.ts` (crc32/buildZip/escapeXml). At minimum the statistical function family must live in one place; otherwise a fix in one copy never reaches the other.

---

## 8. Performance concerns

| Severity | Location | Content |
|---|---|---|
| High | `src/deps.ts:81-106` (`expandRange`) | Expands a range like `A1:XFD1048576` into every cell string. At 1.7e10 elements, memory and time explode. `buildDependencyGraph` calls it for every formula, so a single malicious/huge formula kills the process. It needs a cap (e.g. 1 million cells) and a `#NUM!`/exception policy. |
| Medium | `src/tokenizer.ts:89, 119, 128` | Does `input.slice(i)` on every loop iteration before running the regex. For long formulas (tens of thousands of characters) this is O(n²) copying. Use sticky (`/y`) regexes with `lastIndex`, or slice only once. |
| Medium | `src/evaluator.ts:175, 570-571, 632`, `src/ods-writer.ts:259, 314, 317` | `Math.max(0, ...arr.map(...))` / `Math.max(...map.keys())`. With hundreds of thousands of elements, argument spreading overflows the stack (RangeError: Maximum call stack size exceeded). Compute the maximum in a loop. |
| Medium | `src/xlsx-stream-writer.ts:205` | Allocates `Buffer.allocUnsafe(64KB)` on every `run()` call. With many small `push`es the GC load is high. Reuse a buffer, or make `OUT_CHUNK` dynamic. |
| Medium | `src/xlsb.ts:64` (`parseRecords`) and `src/xls-reader.ts:199` | Expands a whole sheet into `BiffRecord[]` before processing. For large sheets memory nearly doubles. It could be streamed. |
| Low | `src/sheet.ts:207-221` (`getRange`) | For each cell it builds a string with `formatRef` and then runs `normalizeRef` again in `get`. A range read allocates O(number of cells) strings. An API that takes row/column indices directly would be faster. |
| Low | `src/functions/criteria.ts:114`, `eng.ts:318`, `stats3.ts:194`, `lookup2.ts:47`, `text3.ts:101, 170`, `encryption.ts:167, 170`, `dist.ts:437` | `new RegExp(...)` on every call. Criteria strings can be cached. |
| Low | `src/recalc-order.ts:197`, `workbook.ts:118` and others | Defensive copies such as `[...changed]` / `[...this.order]`. They accumulate during frequent recalculation, but the ownership isolation is worth more. |

---

## 9. Potential bugs

| Severity | Location | Content |
|---|---|---|
| Medium | `src/value.ts:94` | `if (!Number.isFinite(n)) return n > 0 ? '#NUM!' : '#NUM!';` — both branches are identical. It is likely the intent was to distinguish `-Infinity` from `+Infinity`, and the original should have been a different code such as `#DIV/0!`, or at least leave the condition meaningful. The behavior is still always `#NUM!`. |
| Medium | `src/sheet.ts:48-54` | `parseRef` accepts `A0` and returns `row = -1`. It also accepts `ZZZ1`, whose column exceeds `XFD`. The caller's `inBounds` (`evaluator.ts:48`) only partly protects against this. `getRange` (`sheet.ts:207`) loops from `r = -1` without validation and produces `formatRef(c, -1)` → `"A0"`. Bounds checking belongs inside `parseRef`. |
| Medium | `src/deps.ts:51-53` vs `src/recalc-order.ts:42-44` | The same-named `cellKey` normalizes the ref in one and calls `normalizeRef` in the other. It works today because callers already normalize, but if `$A$1` or lowercase reaches one of them, the dependency-graph keys diverge. |
| Medium | `src/xlsx.ts:421` | `value = raw === '' ? null : Number(raw);` — a corrupt numeric cell becomes `NaN`, and `NaN` (neither Excel's `#VALUE!` nor `null`) stays in the sheet. If it is not `Number.isFinite`, make it `null` or an error. |
| Low | `src/parser.ts:66-72` | `peek()`/`next()` do not check the array bounds. If the `eof`-token assumption breaks (an abnormal case other than empty input), they return `undefined` as `Token`. |
| Low | `src/xlsx-stream-writer.ts:166` | Depends on Node's private internal API (`_handle`, `_writeState`). There is a fallback via an existence check, but a Node update can silently degrade to "buffer everything and compress at the end", increasing memory usage. |
| Low | `src/evaluator.ts:514-523` (`compare`) | `XlError` is treated as rank 0 and cast with `a as number`. Normally errors are returned earlier so this is unreachable, but calling the public `compare` directly makes two errors compare as "1 (larger)". Narrow the type from `ExcelValue`, or make the error branch explicit. |
| Low | `src/sheet.ts:152-153` | The JSDoc for `getRange` sits right before the "additional info" section and is separated from the actual `getRange` (`:207`). This is a documentation inconsistency, not a code one. |
| Low | `src/value.ts:76` | `Number(t)` turns `"0x10"` into 16 and `"1e3"` into 1000. Excel does not convert hex strings to numbers, so `toNumber`'s semantics diverge from Excel (not pinned by tests). |

---

## 10. Untested exports

There are **141** exports whose identifier (case-insensitive; also trying the dotted form `NORM_DIST` → `NORM.DIST` and `TRUE_FN` → `TRUE`) never appears in the strings of `test/` and `oracle/` (including JSON cases). About 42 of them are types or classes, so there are about 90 real functions. This includes 7 `*_FUNCTIONS` registry constants.

Caution: this is a lower-bound metric meaning "the name is absent from the test strings"; indirect tests through other functions (e.g. `T.TEST` uses `tCdf` internally) are not counted. Conversely, a name that appears only in a comment can be misjudged as "tested".

Main "untested function" groups (Severity: medium):
- `src/functions/dist.ts:251-355`: NORM_S_DIST, NORM_S_INV, NORM_DIST, NORM_INV, EXPON_DIST, POISSON_DIST, BINOM_DIST, BINOM_INV
- `src/functions/dist2.ts:281-712`: BETA_DIST, BETA_INV, CHISQ_DIST, CHISQ_INV, CHISQ_DIST_RT, F_DIST, F_INV, T_DIST, T_INV, T_DIST_2T, T_INV_2T, GAMMA_DIST, GAMMA_INV, HYPGEOM_DIST, LOGNORM_DIST, LOGNORM_INV, NEGBINOM_DIST, WEIBULL_DIST, BINOM_DIST_RANGE, CONFIDENCE_NORM, CONFIDENCE_T
- `src/functions/stats5.ts:198-261`: F_DIST_RT, F_INV_RT, T_DIST_RT, CHISQ_INV_RT, GAMMALN_PRECISE
- `src/functions/stats.ts:87-170`, `stats2.ts:322-451`, `stats3.ts:689-803`, `stats4.ts:55`: MODE_SNGL, STDEV_S, STDEV_P, VAR_S, VAR_P, RANK_EQ, PERCENTILE_INC, QUARTILE_INC, MODE_MULT, Z_TEST, RANK_AVG, PERCENTILE_EXC, QUARTILE_EXC, PERCENTRANK_INC, F_TEST, T_TEST, CHISQ_TEST, SKEW_P, PERCENTRANK_EXC
- `src/functions/math2.ts:239-501`, `math3.ts:250-255`: COVARIANCE_P, COVARIANCE_S, FORECAST_LINEAR, CEILING_MATH, FLOOR_MATH, CEILING_PRECISE, ISO_CEILING, FLOOR_PRECISE
- `src/functions/forecast.ts:453-511`: FORECAST_ETS, FORECAST_ETS_SEASONALITY, FORECAST_ETS_CONFINT, FORECAST_ETS_STAT
- `src/functions/date3.ts:124, 147`: WORKDAY_INTL, NETWORKDAYS_INTL
- `src/functions/array.ts:330`, `date.ts:82`, `groupby.ts:388`, `logic.ts:98`, `lookup.ts:210`, `math.ts:186`, `text.ts:206`: each `*_FUNCTIONS` registry (bundles, not the functions themselves)
- `src/index.ts:102 recalcWorkbook`, `src/locale.ts:15, 19, 24`, `src/ods-writer.ts:186 excelFormulaToOdf`, `src/table.ts:28, 147`, `src/tokenizer.ts:48 tokenize`, `src/value.ts:55-105` (toNumber/toText/toBool etc.), `src/sheet.ts:33, 48` (normalizeRef/parseRef)
- Types/classes: the 5 types in `deps.ts`, `evaluator.ts:22,32`, the option types in `export*.ts`, `sheet.ts:18,28`, the anchor types in `workbook.ts`, `xlsx.ts:80,291`, `xlsb.ts:195,330`, `parser.ts:33 ParseError`, `tokenizer.ts:14,29,35` and so on

Recommendation: the aliases for statistics should have the same inputs as the existing dotted-form tests, so the most efficient step is to enumerate the registry keys and add one meta-test that "every key is evaluated at least once".

---

## Top 10 fixes to prioritize

1. **Cap the range expansion in `src/deps.ts:81-106`** (High) — `A1:XFD1048576` blows up memory. Input validation and a limit error.
2. **Fix the identical branches at `src/value.ts:94`** (Medium) — restore the intended error code. The meaning of the behavior is unreadable.
3. **Stop `input.slice(i)` at `src/tokenizer.ts:89, 119, 128`** (Medium) — remove the O(n²) on long formulas (sticky regex).
4. **Consolidate the duplicated statistical implementations into one place** (Medium) — the `erf`/`lgamma`/`gammaP`/`betaI` family exists in 4–5 copies. A fix in one never reaches the others.
5. **Add bounds validation to `parseRef` in `src/sheet.ts:48-54`** (Medium) — prevent `A0` → row -1. Validate in `getRange` too.
6. **Replace `Math.max(...array)` spreads with loops** (Medium) — `evaluator.ts:175, 570-571, 632`, `ods-writer.ts:259, 314, 317`.
7. **Encapsulate / version-detect the Node internal API dependency at `src/xlsx-stream-writer.ts:166`** (Medium) — avoid silently slowing down when it breaks (a warning or feature flag).
8. **Keep a reason comment and failure info in the silent catch at `src/xlsb.ts:84-88`** (Medium) — the only silent catch.
9. **Unify `cellKey` in `src/deps.ts:51` and `src/recalc-order.ts:42`** (Medium) — one normalization convention.
10. **Clean up unused exports** (Low) — 107 of the 108 are "used only within the same file". Drop `export` or add tests. Also `src/evaluator.ts:756 makeError` and the 5 unused locals (`eng3.ts:429` etc.) can be deleted.

Runners-up: the `Number(raw)` → `NaN` storage bug at `src/xlsx.ts:421` (Medium), and cleaning up backup files such as `oracle/bruteforce-match2.ts.bak-20261220-132845` (Low, repository hygiene).
