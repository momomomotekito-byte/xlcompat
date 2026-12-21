# xlcompat (Rust binding)

A thin binding for using [`xlcompat`](../../README.md) (an Excel-compatible calculation engine) from Rust.
The engine itself is a Node CLI (`bin/xlcompat.ts`), so this crate
launches it with `std::process::Command` and parses standard output.

- No external crate dependencies (the JSON parser is also implemented in-house)
- `cargo test` runs integration tests that actually launch the Node CLI (using a temporary directory)

## Configuration

| Environment variable | Default | Contents |
|---|---|---|
| `XLC_NODE` | `node` | Node command to run |
| `XLC_CLI` | absolute path of `<repo>/bin/xlcompat.ts` | CLI to run |

`Client::with_paths(node, cli)` lets you specify them without going through environment variables.

## Usage

```rust
use xlcompat::{Client, Value};

let client = Client::new();

// Evaluate a formula
let value = client.eval("1+2", None, None)?;
assert_eq!(value, Value::Num(3.0));

// Use a workbook as context
let value = client.eval("A1+1", Some("book.xlsx"), None)?;

// Format conversion
client.convert("book.xlsx", "book.json")?;

// Recalculation (without --out, returns a string in the form "Sheet1!A1 = 123")
let text = client.recalc("book.xlsx", None)?;
client.recalc("book.xlsx", Some("recalculated.xlsx"))?;

// Function list and sheet list
let functions: Vec<String> = client.functions()?;
let sheets: Vec<String> = client.sheets("book.xlsx")?;

// Pivot (the return value is the JSON string of the --json output)
let json = client.pivot("book.xlsx", &["name"], &["qty"], "sum")?;

// Encryption / decryption
client.encrypt("book.xlsx", "encrypted.xlsx", "password")?;
client.decrypt("encrypted.xlsx", "decrypted.xlsx", "password")?;

// Diff of two workbooks
let diff = client.diff("a.xlsx", "b.xlsx")?;
```

## API

| Method | CLI command | Return value |
|---|---|---|
| `Client::new()` | – | Configure from environment variables |
| `Client::with_paths(node, cli)` | – | Explicit specification |
| `eval(formula, file, locale)` | `eval ... --json` | `Value` |
| `convert(src, dst)` | `convert` | `()` |
| `recalc(src, out)` | `recalc [--out]` | stdout `String` (empty when `out` is given) |
| `functions()` | `functions` | `Vec<String>` |
| `sheets(file)` | `sheets --json` | `Vec<String>` |
| `pivot(file, rows, values, func)` | `pivot ... --json` | JSON string |
| `encrypt(src, dst, password)` | `encrypt` | `()` |
| `decrypt(src, dst, password)` | `decrypt` | `()` |
| `diff(a, b)` | `diff` | stdout `String` |
| `node()` / `cli()` | – | Configured node command / CLI path |

### Values and errors

- `Value` … `Null` / `Bool` / `Num(f64)` / `Str` / `Array` / `Object(BTreeMap)`
  - Formula errors (such as `#DIV/0!`) become `Object { "error": "#DIV/0!" }` as specified by the CLI.
- `Error` … holds the CLI's standard error output in the `stderr` field (implements `Display` / `std::error::Error`).

## Tests

```sh
cargo test
```

Node (`node` on PATH) and this repository's CLI are required. No network is used.
Temporary files are created under `std::env::temp_dir()` and removed when the tests finish.

## About Windows paths

Because arguments are passed individually to the CLI via `Command::arg` without a shell, paths containing spaces,
Japanese characters, or backslashes (e.g. `C:\Users\...\my file.csv`) are handled as-is.
The CLI path also uses a lexically normalized absolute path without the `\\?\` prefix.
