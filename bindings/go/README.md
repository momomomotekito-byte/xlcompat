# xlcompat Go Binding

A thin binding for using the Excel-compatible calculation engine [xlcompat](../../README.md) from Go.
Because the engine runs as a Node.js CLI (`bin/xlcompat.ts`), this package
invokes it with `os/exec` and converts the results into Go values. No external modules are used (standard library only).

## Requirements

- Go 1.27 or later
- Node.js 22.6 or later (`node` must be on PATH; direct TypeScript execution is enabled by default from 22.18)
- `bin/xlcompat.ts` from this repository

## Installation

This directory (`bindings/go`) is used as a module.

```sh
go get github.com/momomomotekito-byte/xlcompat/bindings/go
```

To use the local repository directly, add a `replace` directive to `go.mod`.

```go
require github.com/momomomotekito-byte/xlcompat/bindings/go v0.0.0

replace github.com/momomomotekito-byte/xlcompat/bindings/go => ../xlcompat/bindings/go
```

## Configuration

| Environment variable | Meaning | Default |
|---|---|---|
| `XLC_NODE` | node executable | `node` |
| `XLC_CLI` | Path of the CLI script | Absolute path of `bin/xlcompat.ts` in this repository |

`NewClientWith(node, cli)` lets you specify them directly from code.

## Usage

```go
package main

import (
	"fmt"
	"log"

	xlcompat "github.com/momomomotekito-byte/xlcompat/bindings/go"
)

func main() {
	client := xlcompat.NewClient()

	// Evaluate a formula (the return value is any: float64 / string / bool / nil / map, etc.)
	value, err := client.Eval("SUM(1,2,3)", "", "")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println(value) // 6

	// Use a workbook as context
	value, err = client.Eval("B2+B3", "book.xlsx", "ja-JP")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println(value)

	// Format conversion (input/output format is determined by the extension)
	if err := client.Convert("book.csv", "book.xlsx"); err != nil {
		log.Fatal(err)
	}

	// Recalculate and save (if out is empty, returns the display text)
	path, err := client.Recalc("book.xlsx", "recalc.xlsx")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println(path)

	// Sheet names and function list
	sheets, err := client.Sheets("book.xlsx")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println(sheets) // [Sheet1]

	functions, err := client.Functions()
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println(len(functions)) // number of implemented functions
}
```

## API

| Method | Description |
|---|---|
| `NewClient() *Client` | Create a client that reflects the environment variables |
| `NewClientWith(node, cli string) *Client` | Create one with an explicit node / CLI path (empty strings mean defaults) |
| `(*Client) Eval(formula, file, locale string) (any, error)` | Evaluate a formula. `file` is the workbook used as context, `locale` is `en-US` / `ja-JP` |
| `(*Client) Convert(src, dst string) error` | Determine the format and convert |
| `(*Client) Recalc(src, out string) (string, error)` | Recalculate. Returns the path when `out` is given, or the display text when not |
| `(*Client) Functions() ([]string, error)` | List of implemented function names |
| `(*Client) Sheets(file string) ([]string, error)` | List of sheet names |
| `(*Client) Pivot(file string, rows, values []string, fn string) (string, error)` | Pivot summary. The result is JSON (a two-dimensional array of rows) |
| `(*Client) Encrypt(src, dst, password string) error` | Encrypt the xlsx |
| `(*Client) Decrypt(src, dst, password string) error` | Decrypt an encrypted xlsx |
| `(*Client) Diff(a, b string) (string, error)` | Return the cell value diff of two workbooks |

### Errors

If the CLI exits with a non-zero code, `*xlcompat.Error` is returned. `Stderr` holds the CLI error message.

```go
var xerr *xlcompat.Error
if errors.As(err, &xerr) {
	fmt.Println(xerr.Stderr)
}
```

### Handling JSON output

`Eval` parses the CLI's `--json` output into `any` with `encoding/json`. Numbers become `float64`,
objects become `map[string]any`, and `null` becomes `nil`. If it cannot be interpreted as JSON, it is returned as a string.
`Pivot` returns the JSON string as-is, so call `json.Unmarshal` yourself if needed.

## Tests

```sh
go test ./...
```

The tests create a temporary directory (a path containing spaces) and verify CSV-to-XLSX and
XLSX-to-JSON conversion, evaluation, sheet listing, recalculation, pivot, encryption/decryption,
diff, and error handling against the real CLI.
