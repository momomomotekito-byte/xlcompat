# Known divergences (differences from Excel)

xlcompat verifies compatibility with differential testing against Excel as an oracle.
This page records the cases where **Excel's behavior has no externally reproducible, consistent specification, so xlcompat deliberately does not reproduce it**.

## 1. Approximate `MATCH` / `VLOOKUP` on unsorted, mixed-type arrays

Excel's `MATCH(..., 1)` and `MATCH(..., -1)` assume an array that is sorted (ascending or descending) and of a single type.
On arrays that break that assumption the result depends on Excel's internals and is contradictory when observed from outside.

### Measured evidence

236 cases were evaluated in Excel with `oracle/gen-match-probe.ts`, plus 46 more from `oracle/cases.match2.json` and `oracle/cases.match3.json`, and candidate algorithms were brute-forced with `oracle/search-hypotheses.ts` and `oracle/bruteforce-match.ts`.

| Array | lookup | mode | Excel result |
|---|---|---|---|
| `[1, empty, 3]` | 2.5 | 1 | 1 |
| `[11.27, empty, -8.88]` | -8.88 | 1 | 3 |

Both contain an empty cell, but **the empty cell is compared as "greater than lookup" in one case and "less than lookup" in the other**. No single comparison rule explains that.

### Hypotheses tried and results

| Hypothesis | Agreement over all MATCH cases |
|---|---|
| Type filter + binary search | Matches on the defined domain, but not on the boundary cases above |
| Type filter + linear scan (last satisfying position) | Matches for type=1, 64/72 for type=-1 |
| Brute force of binary-search parameters (mid rounding, comparison, update direction) | No implementation matched completely |
| Empty-cell comparison rules (0 / other operand's type / lookup's type / equal to lookup / max / min / ascending-dependent / previous comparison and its inverse) | No complete match in 1728 combinations |
| Exception rules preferring exact matches (type=1 last, type=-1 first) | 273/283 (96.5%), rejected: Excel itself is inconsistent - `[2,2]` type=1 gives 2, `[2,3,2]` type=1 gives 1 |

### Conclusion

On arrays that satisfy the assumption (sorted, same type) xlcompat matches Excel.
Outside the assumption the input is Excel's own undefined behavior, and xlcompat evaluates it with its own sane rule (type filter + binary search).
The compatibility report (`scripts/compat.ts`) separates these as "known undefined behavior" and also reports the compatibility rate for defined behavior only.

## 2. Referential nature of `INDEX` results

Excel's `INDEX` returns a **reference**, so in a context like `MAX(INDEX(B1:B3,1), ...)` a text cell returned by `INDEX` is ignored as "reference-derived".
xlcompat's `INDEX` returns a value, so results can differ when the cell contains text.
Experiments showed that changing `INDEX` to return a range would break ~700 other compatibility cases, so it was not adopted.

## 3. Locale-dependent function names

`JIS` is a Japanese-Excel function name; in English Excel it is `#NAME?` (English Excel calls it `DBCS`).
xlcompat implements both `JIS` and `DBCS`, so against English Excel only `JIS` looks mismatched - that is Excel localization, not a function bug.

## 4. Differences from numeric computation and locale

| Function | Difference | Reason |
|---|---|---|
| `LENB` / `LEFTB` ... | 3 Japanese characters: Excel 9, xlcompat 6 | Excel's DBCS interpretation depends on locale and internal string representation |
| `DOLLAR` | Japanese Excel `¥1,234.57`, English Excel `$1,234.57`, xlcompat `$1,234.57` | Currency symbol is locale-dependent; the oracle Excel was Japanese |
| `RATE` / `IRR` (iterative) | ~1e-9 | Convergence-based: the stopping condition changes the last digits. Cases whose true solution is 0 now return exactly 0 after checking `f(0)=0` |
| `XIRR` | 2e-9 | True 0.08884314992082698: xlcompat 0.08884314992082691 (error 7e-17), Excel 0.08884315192699434 (error 2e-9) - xlcompat is more accurate |
| `SHEET` / `SHEETS` | 1 in single-sheet tests, oracle 8 and 30 | Depends on the workbook's sheet layout; the implementation lazily returns the current sheet position and total |
| `BESSELJ` | 1.4e-10 | Excel approximation error: true J1(2)=0.5767248077568734, xlcompat 0.5767248077568736, Excel 0.5767248078962938 - xlcompat is more accurate |

### Further measurements and current implementation

- **type=0 (exact match) always returns the first match** (79/79 in an additional probe).
- **type=-1 now searches for an exact match first**, improving 100/117 -> 110/117.
- **type=1 treats an empty cell as "the value of the next non-empty cell"**, improving type=1 agreement to 117/120 (not applied to type=-1, where it hurts).
- As a result the main 5 datasets (gen1-gen4, lambda) reached **1410/1410 = 100%**.
- Residuals on the new-function oracle fall into locale differences, Excel's own numeric error, and Excel version differences (REGEX functions).

## Reproduction

```
node oracle/gen-match-probe.ts --out oracle/cases.match.json
powershell -NoProfile -ExecutionPolicy Bypass -File oracle/Extract-Oracle.ps1 -CasesPath oracle/cases.match.json -OutPath oracle/results.match.json
node oracle/search-hypotheses.ts oracle/results.match.json
node oracle/bruteforce-match.ts oracle/results.match.json oracle/results.match2.json
```
