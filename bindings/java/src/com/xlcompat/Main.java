package com.xlcompat;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;

/**
 * XlCompat の使い方の例と簡易テスト。
 *
 * <p>実行方法 (bindings/java で):</p>
 *
 * <pre>
 * javac -d out src/com/xlcompat/*.java
 * java -cp out com.xlcompat.Main
 * </pre>
 *
 * <p>テスト用に一時ディレクトリ (空白を含むパス) を作り、CSV / XLSX を変換・集計・
 * 暗号化して検証する。失敗すると {@link AssertionError} を投げ、終了コード 1 になる。</p>
 */
public final class Main {

  private static int checks;

  private Main() {}

  public static void main(String[] args) {
    System.out.println("xlcompat Java バインディングのサンプル / 簡易テスト");
    System.out.println("例: new XlCompat().eval(\"=SUM(1,2)\", null, null) // => 3");
    System.out.println();

    try {
      runTests();
    } catch (Throwable failure) {
      System.err.println("FAIL: " + failure);
      failure.printStackTrace(System.err);
      System.exit(1);
      return;
    }
    System.out.println("OK: all " + checks + " checks passed");
  }

  private static void runTests() throws IOException {
    XlCompat xl = new XlCompat();
    Path dir = Files.createTempDirectory("xlcompat test ");
    try {
      // --- 入力ファイル (パスに空白を含む) --------------------------------
      Path csv = dir.resolve("data.csv");
      Files.writeString(
          csv, "name,qty\nalpha,10\nbeta,20\nalpha,5\n", StandardCharsets.UTF_8);
      Path other = dir.resolve("other.csv");
      Files.writeString(
          other, "name,qty\nalpha,10\nbeta,25\nalpha,5\n", StandardCharsets.UTF_8);
      Path nums = dir.resolve("nums.csv");
      Files.writeString(nums, "10,20\n30,40\n", StandardCharsets.UTF_8);

      // --- eval --------------------------------------------------------
      check(number(xl.eval("=1+2", null, null)) == 3.0, "eval: =1+2 は 3");
      Object hello = xl.eval("=\"hello\"", null, null);
      check("hello".equals(hello), "eval: 文字列 \"hello\" (実際: " + hello + ")");
      check(Boolean.TRUE.equals(xl.eval("=1=1", null, null)), "eval: =1=1 は true");
      check(number(xl.eval("=SUM(1,2)", null, "ja-JP")) == 3.0, "eval: ja-JP ロケール");
      check(number(xl.eval("=B2*2", nums.toString(), null)) == 80.0, "eval: --file の B2*2 は 80");

      Object error = xl.eval("=1/0", null, null);
      check(error instanceof Map<?, ?> map && "#DIV/0!".equals(map.get("error")),
          "eval: =1/0 は {\"error\":\"#DIV/0!\"}");

      // --- functions ---------------------------------------------------
      List<String> functions = xl.functions();
      check(functions.size() > 100, "functions: 100 個以上 (" + functions.size() + ")");
      check(functions.contains("SUM"), "functions: SUM を含む");
      check(functions.contains("CONCATENATE"), "functions: CONCATENATE を含む");

      // --- sheets / convert --------------------------------------------
      check(List.of("Sheet1").equals(xl.sheets(csv.toString())), "sheets: CSV は [Sheet1]");

      Path xlsx = dir.resolve("data.xlsx");
      xl.convert(csv.toString(), xlsx.toString());
      check(Files.isRegularFile(xlsx), "convert: xlsx が作成された");
      check(List.of("Sheet1").equals(xl.sheets(xlsx.toString())), "sheets: xlsx は [Sheet1]");

      // --- pivot -------------------------------------------------------
      String table = xl.pivot(csv.toString(), List.of("name"), List.of("qty"), "sum");
      check(table.contains("alpha\t15"), "pivot: alpha の合計は 15");
      check(table.contains("beta\t20"), "pivot: beta の合計は 20");

      // --- recalc ------------------------------------------------------
      Path recalculated = dir.resolve("recalc.csv");
      xl.recalc(xlsx.toString(), recalculated.toString());
      String recalculatedText = Files.readString(recalculated, StandardCharsets.UTF_8);
      check(recalculatedText.contains("alpha"), "recalc: 保存した CSV に alpha がある");

      Object listing = xl.recalc(xlsx.toString(), null);
      check(listing instanceof String text && text.contains("Sheet1!A1 = name"),
          "recalc: --out なしはセル一覧の文字列");

      // --- encrypt / decrypt -------------------------------------------
      Path encrypted = dir.resolve("encrypted.xlsx");
      Path decrypted = dir.resolve("decrypted.xlsx");
      xl.encrypt(xlsx.toString(), encrypted.toString(), "secret");
      check(Files.size(encrypted) > 0, "encrypt: 暗号化ファイルができた");
      xl.decrypt(encrypted.toString(), decrypted.toString(), "secret");
      check(List.of("Sheet1").equals(xl.sheets(decrypted.toString())),
          "decrypt: 復号した xlsx を読める");

      boolean wrongPasswordFailed;
      try {
        xl.decrypt(encrypted.toString(), dir.resolve("bad.xlsx").toString(), "wrong");
        wrongPasswordFailed = false;
      } catch (XlCompat.XlCompatException expected) {
        wrongPasswordFailed = true;
      }
      check(wrongPasswordFailed, "decrypt: 誤ったパスワードは XlCompatException");

      // --- diff --------------------------------------------------------
      check("".equals(xl.diff(csv.toString(), csv.toString())), "diff: 同一ファイルは差分なし");
      String difference = xl.diff(csv.toString(), other.toString());
      check(difference.contains("B3: 20 -> 25"), "diff: B3 の差分 20 -> 25 を検出 (実際: " + difference + ")");

      // --- エラー ------------------------------------------------------
      boolean missingFailed;
      try {
        xl.sheets(dir.resolve("missing.xlsx").toString());
        missingFailed = false;
      } catch (XlCompat.XlCompatException expected) {
        missingFailed = true;
      }
      check(missingFailed, "sheets: 存在しないファイルは XlCompatException");
    } finally {
      deleteRecursively(dir);
    }
  }

  /** 数値を double にする (Long / Double のどちらでもよい)。 */
  private static double number(Object value) {
    if (value instanceof Number number) {
      return number.doubleValue();
    }
    throw new AssertionError("数値ではありません: " + value);
  }

  /** 条件を検証する。失敗すると AssertionError (java の assert は -ea が必要なので使わない)。 */
  private static void check(boolean condition, String message) {
    checks++;
    if (!condition) {
      throw new AssertionError(message);
    }
    System.out.println("  ok - " + message);
  }

  private static void deleteRecursively(Path path) throws IOException {
    if (!Files.exists(path)) {
      return;
    }
    if (!Files.isDirectory(path)) {
      Files.delete(path);
      return;
    }
    try (var children = Files.list(path)) {
      for (Path child : children.toList()) {
        deleteRecursively(child);
      }
    }
    Files.delete(path);
  }
}
