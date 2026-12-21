# xlcompat Python Binding

A thin wrapper for using `xlcompat` (an Excel-compatible engine) from Python.
It invokes the Node CLI (`bin/xlcompat.ts`) via `subprocess`. No external packages are needed; it works with the standard library alone.

## Requirements

- Python 3.10 or later
- Node.js 22.6 or later (`node` must be on PATH; direct TypeScript execution is enabled by default from 22.18)

## Installation

There is no packaging metadata, so `pip install` is not used. Put `bindings/python`
on `PYTHONPATH` and import the package:

```powershell
$env:PYTHONPATH = "C:\path\to\xlcompat\bindings\python"
```

## Usage

```python
from xlcompat import XlCompat, XlCompatError

xl = XlCompat()

# Evaluate a formula (converts JSON output into Python values)
xl.eval("=1+2")          # 3
xl.eval('="abc"')        # "abc"
xl.eval("=1/0")          # {"error": "#DIV/0!"}

# Use a workbook as context (Windows backslashes are fine as-is)
xl.eval("=SUM(B2:B3)", file=r"C:\work\book.xlsx")

# Conversion and recalculation
xl.convert("input.csv", "output.xlsx")
xl.recalc("output.xlsx")                  # returns the display text
xl.recalc("output.xlsx", out="recalc.xlsx")  # saves and returns None

# Reading
xl.sheets("output.xlsx")   # ["Sheet1"]
xl.cells("output.xlsx")    # [{"sheet": "Sheet1", "ref": "A1", "value": ..., "formula": None}, ...]
xl.functions()            # ["ABS", "SUM", ...]

# Pivot (tab-separated text)
xl.pivot("output.xlsx", rows=["region"], values=["amount"], func="sum")

# Encryption / decryption
xl.encrypt("output.xlsx", "enc.xlsx", "secret")
xl.decrypt("enc.xlsx", "dec.xlsx", "secret")

# Diff
xl.diff("a.xlsx", "b.xlsx")
```

If the CLI exits non-zero, it raises `XlCompatError` (the message is stderr).

```python
try:
    xl.eval("=1", file="missing.xlsx")
except XlCompatError as exc:
    print(exc)
```

## Configuration

You can specify the CLI through the arguments of `XlCompat(node=..., cli=...)` or through environment variables.

| Setting | Argument | Environment variable | Default |
|---|---|---|---|
| Node command | `node` | `XLC_NODE` | `node` |
| CLI path | `cli` | `XLC_CLI` | `bin/xlcompat.ts` in this repository |

## Tests

```powershell
cd bindings/python
python -m unittest -v
```

The tests call the real CLI, so `node` must be on `PATH`; otherwise the CLI-dependent
tests are skipped.

## Methods

| Method | Return value |
|---|---|
| `eval(formula, file=None, locale=None)` | number / string / boolean / `None` / error dict |
| `convert(src, dst)` | `None` |
| `recalc(src, out=None)` | `None` when `out` is given, text otherwise |
| `functions()` | `list[str]` |
| `sheets(file)` | `list[str]` |
| `cells(file)` | array of cell dicts |
| `pivot(file, rows, values, func="sum")` | tab-separated text |
| `encrypt(src, dst, password)` | `None` |
| `decrypt(src, dst, password)` | `None` |
| `diff(a, b)` | diff text |
