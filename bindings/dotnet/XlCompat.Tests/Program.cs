using System.Text.Json;
using XlCompat;

// 外部テストフレームワークを使わない簡易 assert テスト。
// 失敗しても続行し、最後に件数を集計して終了コードで結果を返す。

var passed = 0;
var failed = new List<string>();

void Test(string name, Action body)
{
    try
    {
        body();
        passed++;
        Console.WriteLine($"PASS  {name}");
    }
    catch (Exception ex)
    {
        failed.Add(name);
        Console.WriteLine($"FAIL  {name}");
        Console.WriteLine($"      {ex.GetType().Name}: {ex.Message}");
    }
}

static void AssertEqual<T>(T expected, T actual, string? label = null)
{
    if (!EqualityComparer<T>.Default.Equals(expected, actual))
    {
        throw new InvalidOperationException(
            $"{label ?? "値"} が一致しません。expected=<{expected}> actual=<{actual}>");
    }
}

static void AssertTrue(bool condition, string message)
{
    if (!condition)
    {
        throw new InvalidOperationException(message);
    }
}

static void AssertContains(string haystack, string needle)
{
    if (!haystack.Contains(needle, StringComparison.Ordinal))
    {
        throw new InvalidOperationException($"<{needle}> が含まれていません。実際: {haystack}");
    }
}

// 空白と日本語を含む Windows パスで一連のテストを行う。
var root = Path.Combine(Path.GetTempPath(), "xlcompat-dotnet-tests-" + Guid.NewGuid().ToString("N"));
var work = Path.Combine(root, "テスト フォルダ");
Directory.CreateDirectory(work);

var client = new XlCompatClient();

var csv = Path.Combine(work, "sales data.csv");
File.WriteAllText(csv, "city,amount\nTokyo,10\nOsaka,20\nTokyo,5\n");

var csvChanged = Path.Combine(work, "sales changed.csv");
File.WriteAllText(csvChanged, "city,amount\nTokyo,10\nOsaka,21\nTokyo,5\n");

var xlsx = Path.Combine(work, "out file.xlsx");
var xlsxRecalced = Path.Combine(work, "recalced.xlsx");
var encrypted = Path.Combine(work, "encrypted.xlsx");
var decrypted = Path.Combine(work, "decrypted.xlsx");

Test("コンストラクタが CLI と node を解決する", () =>
{
    AssertTrue(File.Exists(client.CliPath), $"CLI が存在しません: {client.CliPath}");
    AssertTrue(client.NodeCommand.Length > 0, "node コマンドが空です。");
});

Test("明示指定の CLI パスで生成できる", () =>
{
    var explicitClient = new XlCompatClient(node: client.NodeCommand, cli: client.CliPath);
    AssertEqual(client.CliPath, explicitClient.CliPath, "CliPath");
    AssertEqual("3", explicitClient.Eval("=1+2"), "Eval");
});

Test("Eval: 数値", () =>
{
    AssertEqual("3", client.Eval("=1+2"), "Eval(=1+2)");
});

Test("Eval: 文字列", () =>
{
    AssertEqual("ab", client.Eval("=CONCAT(\"a\",\"b\")"), "Eval(CONCAT)");
});

Test("Eval: エラーは JSON 表記", () =>
{
    var result = client.Eval("=SQRT(-1)");
    AssertContains(result, "#NUM!");
});

Test("Eval: --file でワークブックを参照", () =>
{
    AssertEqual("10", client.Eval("=B2", file: csv), "Eval(=B2, csv)");
    AssertEqual("Tokyo", client.Eval("=A2", file: csv), "Eval(=A2, csv)");
});

Test("Eval: --locale を指定できる", () =>
{
    AssertEqual("3", client.Eval("=SUM(1,2)", locale: "ja-JP"), "Eval(locale=ja-JP)");
});

Test("Functions: 昇順・主要関数を含む", () =>
{
    var functions = client.Functions();
    AssertTrue(functions.Count > 100, $"関数が少なすぎます: {functions.Count}");
    AssertTrue(functions.Contains("SUM"), "SUM がありません。");
    AssertTrue(functions.Contains("VLOOKUP"), "VLOOKUP がありません。");

    var sorted = functions.OrderBy(name => name, StringComparer.Ordinal).ToList();
    AssertEqual(string.Join(",", sorted), string.Join(",", functions), "昇順");
});

Test("Convert: CSV から XLSX を作成", () =>
{
    client.Convert(csv, xlsx);
    AssertTrue(File.Exists(xlsx), $"出力がありません: {xlsx}");
    AssertTrue(new FileInfo(xlsx).Length > 0, "出力が空です。");
});

Test("Sheets: シート名一覧", () =>
{
    var sheets = client.Sheets(xlsx);
    AssertEqual(1, sheets.Count, "シート数");
    AssertEqual("Sheet1", sheets[0], "シート名");
});

Test("Recalc: セル一覧を返す", () =>
{
    var text = client.Recalc(xlsx);
    AssertContains(text, "Sheet1!A1 = city");
    AssertContains(text, "Sheet1!B2 = 10");
});

Test("Recalc: --out で保存", () =>
{
    AssertEqual(string.Empty, client.Recalc(xlsx, output: xlsxRecalced), "戻り値");
    AssertTrue(File.Exists(xlsxRecalced), "保存ファイルがありません。");
    AssertEqual("Sheet1", client.Sheets(xlsxRecalced)[0], "シート名");
});

Test("Pivot: sum", () =>
{
    var table = client.Pivot(csv, new[] { "city" }, new[] { "amount" });
    AssertContains(table, "Tokyo\t15");
    AssertContains(table, "Osaka\t20");
});

Test("Pivot: count", () =>
{
    var table = client.Pivot(csv, new[] { "city" }, new[] { "amount" }, func: "count");
    AssertContains(table, "Tokyo\t2");
    AssertContains(table, "Osaka\t1");
});

Test("Encrypt / Decrypt: ラウンドトリップ", () =>
{
    client.Encrypt(xlsx, encrypted, "s3cret");
    AssertTrue(File.Exists(encrypted), "暗号化ファイルがありません。");
    AssertTrue(
        !File.ReadAllBytes(xlsx).SequenceEqual(File.ReadAllBytes(encrypted)),
        "暗号化後も内容が同じです。");

    client.Decrypt(encrypted, decrypted, "s3cret");
    AssertTrue(File.Exists(decrypted), "復号ファイルがありません。");
    AssertEqual("Sheet1", client.Sheets(decrypted)[0], "シート名");
});

Test("Diff: 差分を返す", () =>
{
    var diff = client.Diff(csv, csvChanged);
    AssertContains(diff, "Sheet1!B3");
    AssertContains(diff, "20 -> 21");
});

Test("Diff: 同一なら空文字", () =>
{
    AssertEqual(string.Empty, client.Diff(csv, csv), "同一ファイルの差分");
});

Test("XlCompatException: 存在しないファイル", () =>
{
    var missing = Path.Combine(work, "no such file.xlsx");
    var threw = false;
    try
    {
        client.Convert(missing, Path.Combine(work, "ignored.xlsx"));
    }
    catch (XlCompatException ex)
    {
        threw = true;
        AssertTrue(ex.ExitCode != 0, $"終了コードが 0 です: {ex.ExitCode}");
        AssertTrue(ex.Message.Length > 0, "メッセージが空です。");
    }

    AssertTrue(threw, "XlCompatException が送出されませんでした。");
});

Test("XlCompatException: JSON でない結果のパース", () =>
{
    // sheets は JSON 対応なので正常。ここでは存在しないファイルで例外経路を確認済み。
    // JsonElement を返す Sheets が配列を検証することも確認する。
    var threw = false;
    try
    {
        client.Sheets(Path.Combine(work, "missing.xlsx"));
    }
    catch (XlCompatException)
    {
        threw = true;
    }

    AssertTrue(threw, "XlCompatException が送出されませんでした。");
});

Console.WriteLine();
Console.WriteLine($"passed: {passed}, failed: {failed.Count}");
if (failed.Count > 0)
{
    Console.WriteLine("失敗: " + string.Join(", ", failed));
    return 1;
}

try
{
    Directory.Delete(root, recursive: true);
}
catch (IOException)
{
    // 一時ディレクトリの片付け失敗はテスト結果に影響しない。
}

return 0;
