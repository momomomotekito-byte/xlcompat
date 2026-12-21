using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace XlCompat;

/// <summary>
/// xlcompat CLI の呼び出しに失敗したことを表す例外。
/// </summary>
public sealed class XlCompatException : Exception
{
    /// <summary>CLI プロセスの終了コード。起動に失敗した場合は -1。</summary>
    public int ExitCode { get; }

    /// <summary>CLI が標準エラー出力に書き出した内容 (取得できた場合)。</summary>
    public string? StandardError { get; }

    public XlCompatException(string message, int exitCode = -1, string? standardError = null)
        : base(message)
    {
        ExitCode = exitCode;
        StandardError = standardError;
    }
}

/// <summary>
/// Node で動作する xlcompat CLI (<c>bin/xlcompat.ts</c>) を
/// <see cref="Process"/> 経由で呼び出す Excel 互換エンジンのクライアント。
/// </summary>
public sealed class XlCompatClient
{
    private readonly string _node;
    private readonly string _cli;

    /// <summary>
    /// クライアントを生成する。
    /// </summary>
    /// <param name="node">
    /// node 実行ファイル。省略時は環境変数 <c>XLC_NODE</c>、それも無ければ <c>"node"</c>。
    /// </param>
    /// <param name="cli">
    /// CLI (<c>bin/xlcompat.ts</c>) のパス。省略時は環境変数 <c>XLC_CLI</c>、
    /// それも無ければリポジトリ内の <c>bin/xlcompat.ts</c> を自動探索する。
    /// </param>
    public XlCompatClient(string? node = null, string? cli = null)
    {
        _node = FirstNonEmpty(node, Environment.GetEnvironmentVariable("XLC_NODE"), "node")!;
        _cli = FirstNonEmpty(cli, Environment.GetEnvironmentVariable("XLC_CLI")) ?? LocateCli();
    }

    /// <summary>使用される node コマンド。</summary>
    public string NodeCommand => _node;

    /// <summary>使用される CLI のパス。</summary>
    public string CliPath => _cli;

    /// <summary>
    /// 数式を評価して結果を文字列で返す。
    /// JSON 結果が文字列ならその中身を、それ以外 (数値・真偽値・エラー等) は JSON 表記を返す。
    /// </summary>
    /// <param name="formula">評価する数式 (先頭の <c>=</c> は省略可)。</param>
    /// <param name="file">コンテキストにするワークブック (省略可)。</param>
    /// <param name="locale">表示ロケール (<c>en-US</c> / <c>ja-JP</c>、省略可)。</param>
    public string Eval(string formula, string? file = null, string? locale = null)
    {
        var args = new List<string>();
        AddLocale(args, locale);
        args.Add("eval");
        args.Add(formula);
        if (file is not null)
        {
            args.Add("--file");
            args.Add(file);
        }

        var element = RunJson(args.ToArray());
        return element.ValueKind == JsonValueKind.String
            ? element.GetString() ?? string.Empty
            : element.GetRawText();
    }

    /// <summary>入力ワークブックを出力形式へ変換する (拡張子で形式を判定)。</summary>
    public void Convert(string src, string dst)
    {
        Run("convert", src, dst);
    }

    /// <summary>
    /// ワークブックを再計算する。
    /// <paramref name="output"/> を指定するとその形式で保存し空文字を返す。
    /// 省略時は再計算結果のセル一覧を返す。
    /// </summary>
    public string Recalc(string src, string? output = null)
    {
        if (output is null)
        {
            return Run("recalc", src).Stdout.TrimEnd();
        }

        Run("recalc", src, "--out", output);
        return string.Empty;
    }

    /// <summary>実装されている関数名の一覧 (昇順)。</summary>
    public IReadOnlyList<string> Functions()
    {
        var stdout = Run("functions").Stdout;
        return SplitLines(stdout);
    }

    /// <summary>ワークブックのシート名一覧。</summary>
    public IReadOnlyList<string> Sheets(string file)
    {
        var element = RunJson("sheets", file);
        if (element.ValueKind != JsonValueKind.Array)
        {
            throw new XlCompatException("sheets: 配列の JSON が返りませんでした。", 0, element.GetRawText());
        }

        var names = new List<string>();
        foreach (var item in element.EnumerateArray())
        {
            names.Add(item.GetString() ?? string.Empty);
        }

        return names;
    }

    /// <summary>
    /// 先頭シートのデータをピボット集計し、タブ区切りの表として返す。
    /// </summary>
    /// <param name="file">入力ワークブック。</param>
    /// <param name="rows">行フィールド (ヘッダー名 / 列文字 / 0 始まりの列番号)。</param>
    /// <param name="values">集計する値フィールド。</param>
    /// <param name="func">集計関数 (<c>sum</c> / <c>count</c> / <c>average</c> / <c>min</c> / <c>max</c>)。</param>
    public string Pivot(string file, string[] rows, string[] values, string func = "sum")
    {
        var args = new List<string> { "pivot", file };
        foreach (var row in rows)
        {
            args.Add("--row");
            args.Add(row);
        }

        foreach (var value in values)
        {
            args.Add("--value");
            args.Add(value);
        }

        args.Add("--func");
        args.Add(func);

        return JsonGridToText(RunJson(args.ToArray()));
    }

    /// <summary>xlsx をパスワードで暗号化する。</summary>
    public void Encrypt(string src, string dst, string password)
    {
        Run("encrypt", src, dst, "--password", password);
    }

    /// <summary>パスワードで暗号化された xlsx を復号する。</summary>
    public void Decrypt(string src, string dst, string password)
    {
        Run("decrypt", src, dst, "--password", password);
    }

    /// <summary>2 つのワークブックを再計算し、セル値の差分を返す (差分なしなら空文字)。</summary>
    public string Diff(string a, string b)
    {
        return Run("diff", a, b).Stdout.TrimEnd();
    }

    // ---- 内部実装 -------------------------------------------------------

    private readonly record struct ProcessResult(string Stdout, string Stderr, int ExitCode);

    private static void AddLocale(List<string> args, string? locale)
    {
        // CLI は --locale をグローバル (コマンドより前) でのみ受け付ける。
        if (locale is null)
        {
            return;
        }

        args.Add("--locale");
        args.Add(locale);
    }

    private JsonElement RunJson(params string[] args)
    {
        var full = new List<string>(args) { "--json" };
        var result = Run(full.ToArray());
        var text = result.Stdout.Trim();
        try
        {
            using var document = JsonDocument.Parse(text);
            return document.RootElement.Clone();
        }
        catch (JsonException ex)
        {
            throw new XlCompatException(
                $"JSON として解釈できませんでした: {ex.Message}",
                result.ExitCode,
                result.Stdout);
        }
    }

    private ProcessResult Run(params string[] args)
    {
        var startInfo = new ProcessStartInfo
        {
            FileName = _node,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
        };

        // Windows のパス (空白・日本語・バックスラッシュ) を安全に渡すため
        // 自前でクォートせず ArgumentList に 1 引数ずつ積む。
        startInfo.ArgumentList.Add(_cli);
        foreach (var arg in args)
        {
            startInfo.ArgumentList.Add(arg);
        }

        using var process = new Process { StartInfo = startInfo };
        try
        {
            process.Start();
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            throw new XlCompatException($"node を起動できませんでした: {_node}", -1, ex.Message);
        }

        // 出力と待機を並行させ、パイプのデッドロックを避ける。
        var stdoutTask = process.StandardOutput.ReadToEndAsync();
        var stderrTask = process.StandardError.ReadToEndAsync();
        process.WaitForExit();
        var stdout = stdoutTask.GetAwaiter().GetResult();
        var stderr = stderrTask.GetAwaiter().GetResult();

        if (process.ExitCode != 0)
        {
            var message = string.IsNullOrWhiteSpace(stderr) ? stdout.Trim() : stderr.Trim();
            throw new XlCompatException(
                $"xlcompat が終了コード {process.ExitCode} で失敗しました: {message}",
                process.ExitCode,
                stderr);
        }

        return new ProcessResult(stdout, stderr, process.ExitCode);
    }

    private static IReadOnlyList<string> SplitLines(string text)
    {
        var lines = new List<string>();
        foreach (var line in text.Split('\n'))
        {
            var trimmed = line.TrimEnd('\r');
            if (trimmed.Length > 0)
            {
                lines.Add(trimmed);
            }
        }

        return lines;
    }

    private static string JsonGridToText(JsonElement element)
    {
        if (element.ValueKind != JsonValueKind.Array)
        {
            return element.GetRawText();
        }

        var lines = new List<string>();
        foreach (var row in element.EnumerateArray())
        {
            if (row.ValueKind != JsonValueKind.Array)
            {
                lines.Add(CellText(row));
                continue;
            }

            lines.Add(string.Join('\t', row.EnumerateArray().Select(CellText)));
        }

        return string.Join('\n', lines);
    }

    private static string CellText(JsonElement element)
    {
        return element.ValueKind switch
        {
            JsonValueKind.String => element.GetString() ?? string.Empty,
            JsonValueKind.Null => string.Empty,
            JsonValueKind.True => "TRUE",
            JsonValueKind.False => "FALSE",
            JsonValueKind.Object when element.TryGetProperty("error", out var error) =>
                error.GetString() ?? "#ERROR!",
            _ => element.GetRawText(),
        };
    }

    private static string? FirstNonEmpty(params string?[] candidates)
    {
        foreach (var candidate in candidates)
        {
            if (!string.IsNullOrWhiteSpace(candidate))
            {
                return candidate;
            }
        }

        return null;
    }

    private static string LocateCli()
    {
        foreach (var start in new[] { AppContext.BaseDirectory, Environment.CurrentDirectory })
        {
            var dir = new DirectoryInfo(start);
            while (dir is not null)
            {
                var candidate = Path.Combine(dir.FullName, "bin", "xlcompat.ts");
                if (File.Exists(candidate))
                {
                    return candidate;
                }

                dir = dir.Parent;
            }
        }

        throw new XlCompatException(
            "bin/xlcompat.ts が見つかりませんでした。環境変数 XLC_CLI で CLI のパスを指定してください。");
    }
}
