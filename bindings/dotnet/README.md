# xlcompat .NET Binding

A thin wrapper for using xlcompat (an Excel-compatible calculation engine) from C# (.NET 8).
The engine itself is the Node CLI (`bin/xlcompat.ts`), invoked through `System.Diagnostics.Process`.

## Requirements

- .NET 8 SDK (`dotnet --version` reports 8.x)
- Node.js 22.6 or later (direct TypeScript execution is enabled by default from 22.18; 24 recommended)

## Layout

| Path | Contents |
|---|---|
| `XlCompat/XlCompat.csproj` | Library (net8.0, Nullable enable) |
| `XlCompat/XlCompatClient.cs` | `XlCompatClient` / `XlCompatException` |
| `XlCompat.Tests/XlCompat.Tests.csproj` | Simple assert-based console-app tests (`OutputType=Exe`) |
| `XlCompat.Tests/Program.cs` | The tests themselves |

There are no references to external NuGet packages (`System.Text.Json` / `System.Diagnostics` are part of the standard library).
That is why `dotnet restore` works even offline.

## Running the tests

From the repository root:

```powershell
dotnet run --project bindings\dotnet\XlCompat.Tests\XlCompat.Tests.csproj -c Release
```

On success each test is marked `PASS`, and `passed: 19, failed: 0` is printed at the end.
If even one test fails, the process exits with code 1.

## Usage

```csharp
using XlCompat;

var client = new XlCompatClient();

string value = client.Eval("=1+2");                 // "3"
string text  = client.Eval("=CONCAT(\"a\",\"b\")"); // "ab"
string err   = client.Eval("=SQRT(-1)");            // '{"error":"#NUM!"}'

client.Convert("input.csv", "output.xlsx");
var sheets = client.Sheets("output.xlsx");          // ["Sheet1"]
string recalc = client.Recalc("output.xlsx");       // list of "Sheet1!A1 = ..."
client.Recalc("output.xlsx", output: "fixed.xlsx"); // recalculate and save

string pivot = client.Pivot(
    "input.csv",
    rows:   new[] { "city" },
    values: new[] { "amount" },
    func:   "sum");                                // tab-separated summary table

client.Encrypt("output.xlsx", "secret.xlsx", "password");
client.Decrypt("secret.xlsx", "plain.xlsx", "password");

string diff = client.Diff("a.xlsx", "b.xlsx");       // cell value diff (empty string if none)
```

## API

`public sealed class XlCompatClient`

| Member | Description |
|---|---|
| `XlCompatClient(string? node = null, string? cli = null)` | Explicitly specify node / CLI. When omitted, environment variables are used, then automatic discovery. |
| `string NodeCommand` | The node command in use. |
| `string CliPath` | Absolute path of the CLI in use. |
| `string Eval(string formula, string? file = null, string? locale = null)` | Evaluate a formula. |
| `void Convert(string src, string dst)` | Convert the format according to the extension. |
| `string Recalc(string src, string? output = null)` | Recalculate. When `output` is given, saves and returns an empty string; when omitted, returns the cell listing. |
| `IReadOnlyList<string> Functions()` | Implemented function names (ascending order). |
| `IReadOnlyList<string> Sheets(string file)` | List of sheet names. |
| `string Pivot(string file, string[] rows, string[] values, string func = "sum")` | Returns a pivot summary as tab-separated text. |
| `void Encrypt(string src, string dst, string password)` | Encrypt the xlsx. |
| `void Decrypt(string src, string dst, string password)` | Decrypt. |
| `string Diff(string a, string b)` | Cell value diff of two workbooks. |

`public sealed class XlCompatException : Exception`

- `int ExitCode` … CLI exit code (-1 for a launch failure)
- `string? StandardError` … CLI standard error output

## Environment variables

| Variable | Default | Purpose |
|---|---|---|
| `XLC_NODE` | `node` | node executable |
| `XLC_CLI` | absolute path of `bin/xlcompat.ts` in this repository | CLI path |

When `XLC_CLI` is omitted, `bin/xlcompat.ts` is searched for upward from the executable's location and the current directory.
If it is not found, an `XlCompatException` is thrown.

## Implementation notes

- **Windows paths**: because each argument is passed individually through `ProcessStartInfo.ArgumentList`,
  quoting never breaks even for paths containing spaces, Japanese characters, or backslashes.
- **Encoding**: standard output and standard error are read as UTF-8.
- **JSON**: commands that support `--json` are run with `--json` and parsed with
  `System.Text.Json`. For `Eval`, if the JSON is a string, its contents are returned;
  numbers, booleans, errors, etc. are returned as their JSON representation.
- **Locale**: the CLI accepts `--locale` before or after the command; `Eval` places it
  before the command internally.
- **Errors**: when the CLI exits with a non-zero code, an `XlCompatException` is thrown.
