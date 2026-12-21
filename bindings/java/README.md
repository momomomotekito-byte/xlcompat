# xlcompat Java Binding

A small binding for using xlcompat (an Excel-compatible engine) from Java.
Because the engine runs as a Node CLI (`bin/xlcompat.ts`), the Java side
starts the CLI with `ProcessBuilder` and reads its standard output.
There are no external dependencies; it works with the Java standard library alone.

## Requirements

- JDK 21 (`javac` / `java`)
- Node.js 22.6 or later (direct TypeScript execution is enabled by default from 22.18; verified with 24 in this repository)
- `bin/xlcompat.ts` from this repository

## File layout

```
bindings/java/
  README.md
  src/com/xlcompat/XlCompat.java   … the binding itself (includes a JSON parser)
  src/com/xlcompat/Main.java       … usage example and simple tests
```

## Compiling

Run in the `bindings/java` directory.

```
javac -d out src/com/xlcompat/*.java
```

## Running (simple tests)

```
java -cp out com.xlcompat.Main
```

When all checks succeed it prints `OK: all 22 checks passed` and exits with code 0;
on failure it prints `FAIL: ...` and exits with code 1.

## Usage

```java
import com.xlcompat.XlCompat;
import java.util.List;

XlCompat xl = new XlCompat();

// Evaluate a formula (it is JSON, so it is parsed into numbers, strings, booleans, arrays, and objects)
Object value = xl.eval("=SUM(1,2)", null, null);          // 3 (Long)
Object text  = xl.eval("=\"hello\"", null, null);           // "hello" (String)
Object error = xl.eval("=1/0", null, null);                 // {error=#DIV/0!} (Map)

// Use a workbook as context / specify a locale
Object cell = xl.eval("=B2*2", "data.xlsx", "ja-JP");

// Listings
List<String> functions = xl.functions();   // implemented function names
List<String> sheets    = xl.sheets("data.xlsx");

// Conversion, recalculation, diff
xl.convert("data.csv", "data.xlsx");
Object listing = xl.recalc("data.xlsx", null);            // cell listing string
xl.recalc("data.xlsx", "recalc.csv");                      // save as CSV

// Pivot (tab-separated table)
String table = xl.pivot("data.csv", List.of("name"), List.of("qty"), "sum");

// Encryption / decryption
xl.encrypt("data.xlsx", "encrypted.xlsx", "secret");
xl.decrypt("encrypted.xlsx", "decrypted.xlsx", "secret");

// Diff (empty string if none)
String diff = xl.diff("a.xlsx", "b.xlsx");
```

## API

| Method | Corresponding CLI | Return value |
|---|---|---|
| `XlCompat()` | — | Determines node / CLI from environment variables |
| `XlCompat(String node, String cli)` | — | Explicit specification (null / empty means default) |
| `Object eval(String formula, String file, String locale)` | `eval --json` | Value parsed from JSON |
| `void convert(String src, String dst)` | `convert` | none |
| `Object recalc(String src, String out)` | `recalc [--out]` | If `out` is null, the cell listing string; when specified, an empty string |
| `List<String> functions()` | `functions` | List of function names |
| `List<String> sheets(String file)` | `sheets --json` | List of sheet names |
| `String pivot(String file, List<String> rows, List<String> values, String func)` | `pivot` | Tab-separated table (the first row is the header) |
| `void encrypt(String src, String dst, String password)` | `encrypt` | none |
| `void decrypt(String src, String dst, String password)` | `decrypt` | none |
| `String diff(String a, String b)` | `diff` | Diff text (empty string if none) |

If the CLI exits with a code other than 0,
`XlCompat.XlCompatException` (a RuntimeException) is thrown.

## Configuration (environment variables)

| Variable | Default | Meaning |
|---|---|---|
| `XLC_NODE` | `node` | Node.js command |
| `XLC_CLI` | absolute path of the repository's `bin/xlcompat.ts` | CLI path |

When `XLC_CLI` is not specified, it searches from the current directory upward for `bin/xlcompat.ts`;
if not found there, it searches from the class location, and finally uses the absolute path `bin/xlcompat.ts`.

## Output conversion rules

- If the output is JSON, it is parsed and returned.
  - Array → `java.util.List` (`ArrayList`)
  - Object → `java.util.Map` (`LinkedHashMap`)
  - Integer → `Long`, decimal / exponent → `Double`
  - Boolean / null → `Boolean` / `null`
- If it is not JSON, the string with the trailing newline removed is returned.
- The error value of `eval` becomes a Map such as `{"error":"#DIV/0!"}`.

## Notes

- **Windows quoting**: with `ProcessBuilder`'s default quoting, `"` inside formulas is not passed
  correctly to node, so on Windows `XlCompat` sets
  `jdk.lang.Process.allowAmbiguousCommands=false`. If it is loaded after the application has already
  started a process, it may have no effect. In that case, specify
  `-Djdk.lang.Process.allowAmbiguousCommands=false` when starting the JVM.
- Even if a path contains spaces or Japanese characters, each argument is handled individually by
  `ProcessBuilder`, so no quoting is necessary.
- `pivot` returns a tab-separated table. If values contain tabs or newlines the table breaks,
  so use the CLI's `--json` directly for such data.
- Standard output and standard error are read as UTF-8.
