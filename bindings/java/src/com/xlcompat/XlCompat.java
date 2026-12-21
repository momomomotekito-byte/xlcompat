package com.xlcompat;

import java.io.IOException;
import java.io.InputStream;
import java.io.InputStreamReader;
import java.io.Reader;
import java.net.URISyntaxException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * xlcompat (Excel 互換エンジン) の Java バインディング。
 *
 * <p>エンジンは Node の CLI ({@code bin/xlcompat.ts}) として動く。このクラスは
 * {@link ProcessBuilder} で CLI を起動し、標準出力を JSON ならパースして返す。</p>
 *
 * <pre>{@code
 * XlCompat xl = new XlCompat();
 * Object value = xl.eval("=SUM(1,2)", null, null); // 3 (Long)
 * }</pre>
 *
 * <p>node コマンドは環境変数 {@code XLC_NODE} (既定 {@code "node"})、
 * CLI のパスは {@code XLC_CLI} (既定: このリポジトリの {@code bin/xlcompat.ts} の絶対パス)
 * で上書きできる。</p>
 */
public final class XlCompat {

  /** リポジトリ内の CLI の相対パス。 */
  private static final Path CLI_RELATIVE = Paths.get("bin", "xlcompat.ts");

  static {
    // Windows の ProcessBuilder は既定 (allowAmbiguousCommands=true) だと引数内の
    // 二重引用符をエスケープせず、node 側で `="hello"` が `=hello` に化ける。
    // 厳密な引用符処理に切り替えて数式をそのまま渡せるようにする。
    if (System.getProperty("os.name", "").toLowerCase().contains("win")) {
      System.setProperty("jdk.lang.Process.allowAmbiguousCommands", "false");
    }
  }

  private final String node;
  private final String cli;

  /** 環境変数または自動検出から node / CLI を決めて生成する。 */
  public XlCompat() {
    this(env("XLC_NODE", "node"), defaultCli());
  }

  /**
   * node コマンドと CLI のパスを明示して生成する。
   *
   * @param node node コマンド (null / 空なら {@code "node"})
   * @param cli CLI のパス (null / 空なら自動検出)
   */
  public XlCompat(String node, String cli) {
    this.node = node == null || node.isBlank() ? "node" : node;
    this.cli = cli == null || cli.isBlank() ? defaultCli() : cli;
  }

  /**
   * 数式を評価する。
   *
   * @param formula 数式 ({@code =} はあってもなくてもよい)
   * @param file コンテキストにするワークブック (不要なら null)
   * @param locale {@code en-US} / {@code ja-JP} (不要なら null)
   * @return JSON ならパースした値 (数値・文字列・真偽値・null・配列・オブジェクト)、
   *     そうでなければ文字列。エラー値は {@code {"error":"#DIV/0!"}} のような Map。
   */
  public Object eval(String formula, String file, String locale) {
    List<String> args = new ArrayList<>();
    addLocale(args, locale);
    args.add("eval");
    args.add(formula);
    args.add("--json");
    if (file != null) {
      args.add("--file");
      args.add(file);
    }
    return parseOutput(run(args.toArray(new String[0])));
  }

  /**
   * 形式を判定して変換する。
   *
   * @param src 入力ファイル (xlsx / xlsm / ods / xls / xlsb / csv)
   * @param dst 出力ファイル (拡張子で形式が決まる)
   */
  public void convert(String src, String dst) {
    run("convert", src, dst);
  }

  /**
   * ワークブックを再計算する。
   *
   * @param src 入力ワークブック
   * @param out 保存先 (null なら再計算したセル一覧の文字列を返す)
   * @return {@code out} が null なら {@code "Sheet1!A1 = 123"} 形式の文字列、
   *     そうでなければ空文字列
   */
  public Object recalc(String src, String out) {
    List<String> args = new ArrayList<>();
    args.add("recalc");
    args.add(src);
    if (out != null) {
      args.add("--out");
      args.add(out);
    }
    return parseOutput(run(args.toArray(new String[0])));
  }

  /** 実装している関数名の一覧 (昇順)。 */
  public List<String> functions() {
    String output = run("functions");
    List<String> names = new ArrayList<>();
    for (String line : output.split("\\R")) {
      if (!line.isEmpty()) {
        names.add(line);
      }
    }
    return names;
  }

  /** ワークブックのシート名の一覧。 */
  public List<String> sheets(String file) {
    Object parsed = parseOutput(run("sheets", file, "--json"));
    if (!(parsed instanceof List<?> list)) {
      throw new XlCompatException("sheets: 想定外の出力: " + parsed);
    }
    List<String> names = new ArrayList<>();
    for (Object item : list) {
      names.add(String.valueOf(item));
    }
    return names;
  }

  /**
   * 先頭シートのデータ (1 行目がヘッダー) をピボット集計する。
   *
   * @param file 入力ワークブック
   * @param rows 行フィールド (ヘッダー名 / 列文字 / 0 始まりの列番号)
   * @param values 集計する値フィールド
   * @param func 集計関数 (sum / count / average / min / max。null なら sum)
   * @return 集計結果 (タブ区切り、1 行目はヘッダー) の文字列
   */
  public String pivot(String file, List<String> rows, List<String> values, String func) {
    if (rows == null || rows.isEmpty()) {
      throw new XlCompatException("pivot: rows は 1 つ以上必要です");
    }
    if (values == null || values.isEmpty()) {
      throw new XlCompatException("pivot: values は 1 つ以上必要です");
    }
    List<String> args = new ArrayList<>();
    args.add("pivot");
    args.add(file);
    for (String row : rows) {
      args.add("--row");
      args.add(row);
    }
    for (String value : values) {
      args.add("--value");
      args.add(value);
    }
    if (func != null && !func.isBlank()) {
      args.add("--func");
      args.add(func);
    }
    return run(args.toArray(new String[0])).stripTrailing();
  }

  /** xlsx をパスワードで暗号化する。 */
  public void encrypt(String src, String dst, String password) {
    run("encrypt", src, dst, "--password", requirePassword(password));
  }

  /** パスワードで暗号化された xlsx を復号する。 */
  public void decrypt(String src, String dst, String password) {
    run("decrypt", src, dst, "--password", requirePassword(password));
  }

  /**
   * 2 つのワークブックを再計算してセル値の差分を返す。
   *
   * @return 差分のテキスト (差分がなければ空文字列)
   */
  public String diff(String a, String b) {
    return run("diff", a, b).stripTrailing();
  }

  // ------------------------------------------------------------------
  // 内部
  // ------------------------------------------------------------------

  private static String requirePassword(String password) {
    if (password == null || password.isEmpty()) {
      throw new XlCompatException("password は必須です");
    }
    return password;
  }

  private static void addLocale(List<String> args, String locale) {
    if (locale != null && !locale.isBlank()) {
      args.add("--locale");
      args.add(locale);
    }
  }

  private static String env(String name, String fallback) {
    String value = System.getenv(name);
    return value == null || value.isEmpty() ? fallback : value;
  }

  /** XLC_CLI、リポジトリ探索、クラスの位置の順に CLI の絶対パスを決める。 */
  private static String defaultCli() {
    String fromEnv = System.getenv("XLC_CLI");
    if (fromEnv != null && !fromEnv.isEmpty()) {
      return fromEnv;
    }
    Path found = findCli(Paths.get("").toAbsolutePath());
    if (found == null) {
      try {
        Path location =
            Paths.get(XlCompat.class.getProtectionDomain().getCodeSource().getLocation().toURI());
        found = findCli(location);
      } catch (URISyntaxException | SecurityException | NullPointerException ignored) {
        // 位置が取れない環境では下のフォールバックを使う
      }
    }
    if (found != null) {
      return found.toString();
    }
    return CLI_RELATIVE.toAbsolutePath().toString();
  }

  /** 起点から親ディレクトリを上り、bin/xlcompat.ts を探す。 */
  private static Path findCli(Path start) {
    Path dir = start;
    while (dir != null) {
      Path candidate = dir.resolve(CLI_RELATIVE);
      if (Files.isRegularFile(candidate)) {
        return candidate.toAbsolutePath().normalize();
      }
      dir = dir.getParent();
    }
    return null;
  }

  /**
   * CLI を 1 回実行して標準出力を返す。
   *
   * @throws XlCompatException 起動できない、または終了コードが 0 でない場合
   */
  private String run(String... args) {
    List<String> command = new ArrayList<>();
    command.add(node);
    command.add(cli);
    Collections.addAll(command, args);

    ProcessBuilder builder = new ProcessBuilder(command);
    Process process;
    try {
      process = builder.start();
    } catch (IOException e) {
      throw new XlCompatException(
          "xlcompat を起動できません (node=" + node + ", cli=" + cli + "): " + e.getMessage(), e);
    }

    StringBuilder stderr = new StringBuilder();
    Thread drain =
        new Thread(
            () -> {
              try (Reader reader =
                  new InputStreamReader(process.getErrorStream(), StandardCharsets.UTF_8)) {
                char[] buffer = new char[4096];
                int read;
                while ((read = reader.read(buffer)) != -1) {
                  stderr.append(buffer, 0, read);
                }
              } catch (IOException ignored) {
                // プロセス終了時のストリーム切断は無視する
              }
            },
            "xlcompat-stderr");
    drain.setDaemon(true);
    drain.start();

    String stdout;
    try (InputStream in = process.getInputStream()) {
      stdout = new String(in.readAllBytes(), StandardCharsets.UTF_8);
    } catch (IOException e) {
      throw new XlCompatException("xlcompat の出力を読めません: " + e.getMessage(), e);
    }

    int exit;
    try {
      exit = process.waitFor();
      drain.join();
    } catch (InterruptedException e) {
      Thread.currentThread().interrupt();
      throw new XlCompatException("xlcompat が中断されました", e);
    }

    if (exit != 0) {
      String message = stderr.toString().trim();
      if (message.isEmpty()) {
        message = stdout.trim();
      }
      throw new XlCompatException("xlcompat コマンドが失敗しました (exit " + exit + "): " + message);
    }
    return stdout;
  }

  /** 出力が JSON ならパースし、そうでなければ文字列として返す。 */
  private static Object parseOutput(String output) {
    String text = output.stripTrailing();
    if (text.isEmpty()) {
      return "";
    }
    try {
      return Json.parse(text);
    } catch (RuntimeException e) {
      return text;
    }
  }

  /** xlcompat の実行に失敗したときに投げる例外。 */
  public static final class XlCompatException extends RuntimeException {
    private static final long serialVersionUID = 1L;

    public XlCompatException(String message) {
      super(message);
    }

    public XlCompatException(String message, Throwable cause) {
      super(message, cause);
    }
  }

  /**
   * 最小限の JSON パーサ (標準ライブラリのみ)。
   *
   * <p>配列は {@link ArrayList}、オブジェクトは {@link LinkedHashMap}、数値は
   * 整数なら {@link Long}、小数・指数なら {@link Double} として返す。</p>
   */
  private static final class Json {
    private final String text;
    private int pos;

    private Json(String text) {
      this.text = text;
    }

    static Object parse(String text) {
      Json json = new Json(text);
      json.skipWhitespace();
      Object value = json.readValue();
      json.skipWhitespace();
      if (json.pos != text.length()) {
        throw new IllegalArgumentException("JSON の後に余分な文字があります: " + json.pos);
      }
      return value;
    }

    private void skipWhitespace() {
      while (pos < text.length()) {
        char c = text.charAt(pos);
        if (c == ' ' || c == '\t' || c == '\n' || c == '\r') {
          pos++;
        } else {
          break;
        }
      }
    }

    private Object readValue() {
      if (pos >= text.length()) {
        throw new IllegalArgumentException("JSON が途中で終わっています");
      }
      char c = text.charAt(pos);
      switch (c) {
        case '{':
          return readObject();
        case '[':
          return readArray();
        case '"':
          return readString();
        case 't':
          expect("true");
          return Boolean.TRUE;
        case 'f':
          expect("false");
          return Boolean.FALSE;
        case 'n':
          expect("null");
          return null;
        default:
          return readNumber();
      }
    }

    private Map<String, Object> readObject() {
      Map<String, Object> map = new LinkedHashMap<>();
      pos++; // {
      skipWhitespace();
      if (peek() == '}') {
        pos++;
        return map;
      }
      while (true) {
        skipWhitespace();
        String key = readString();
        skipWhitespace();
        if (peek() != ':') {
          throw new IllegalArgumentException("':' がありません: " + pos);
        }
        pos++;
        skipWhitespace();
        map.put(key, readValue());
        skipWhitespace();
        char c = peek();
        pos++;
        if (c == '}') {
          return map;
        }
        if (c != ',') {
          throw new IllegalArgumentException("',' か '}' が必要です: " + pos);
        }
      }
    }

    private List<Object> readArray() {
      List<Object> list = new ArrayList<>();
      pos++; // [
      skipWhitespace();
      if (peek() == ']') {
        pos++;
        return list;
      }
      while (true) {
        skipWhitespace();
        list.add(readValue());
        skipWhitespace();
        char c = peek();
        pos++;
        if (c == ']') {
          return list;
        }
        if (c != ',') {
          throw new IllegalArgumentException("',' か ']' が必要です: " + pos);
        }
      }
    }

    private String readString() {
      if (peek() != '"') {
        throw new IllegalArgumentException("文字列が必要です: " + pos);
      }
      pos++;
      StringBuilder sb = new StringBuilder();
      while (pos < text.length()) {
        char c = text.charAt(pos++);
        if (c == '"') {
          return sb.toString();
        }
        if (c != '\\') {
          sb.append(c);
          continue;
        }
        if (pos >= text.length()) {
          break;
        }
        char escape = text.charAt(pos++);
        switch (escape) {
          case '"' -> sb.append('"');
          case '\\' -> sb.append('\\');
          case '/' -> sb.append('/');
          case 'b' -> sb.append('\b');
          case 'f' -> sb.append('\f');
          case 'n' -> sb.append('\n');
          case 'r' -> sb.append('\r');
          case 't' -> sb.append('\t');
          case 'u' -> {
            if (pos + 4 > text.length()) {
              throw new IllegalArgumentException("\\u エスケープが不完全です");
            }
            sb.append((char) Integer.parseInt(text.substring(pos, pos + 4), 16));
            pos += 4;
          }
          default -> throw new IllegalArgumentException("不正なエスケープ: \\" + escape);
        }
      }
      throw new IllegalArgumentException("文字列が閉じられていません");
    }

    private Object readNumber() {
      int start = pos;
      while (pos < text.length()) {
        char c = text.charAt(pos);
        if ((c >= '0' && c <= '9') || c == '-' || c == '+' || c == '.' || c == 'e' || c == 'E') {
          pos++;
        } else {
          break;
        }
      }
      String number = text.substring(start, pos);
      if (number.isEmpty()) {
        throw new IllegalArgumentException("値を解釈できません: " + pos);
      }
      try {
        if (number.indexOf('.') < 0 && number.indexOf('e') < 0 && number.indexOf('E') < 0) {
          return Long.parseLong(number);
        }
        return Double.parseDouble(number);
      } catch (NumberFormatException e) {
        throw new IllegalArgumentException("不正な数値: " + number, e);
      }
    }

    private char peek() {
      if (pos >= text.length()) {
        throw new IllegalArgumentException("JSON が途中で終わっています");
      }
      return text.charAt(pos);
    }

    private void expect(String literal) {
      if (!text.startsWith(literal, pos)) {
        throw new IllegalArgumentException(literal + " が必要です: " + pos);
      }
      pos += literal.length();
    }
  }
}
