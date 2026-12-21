//! xlcompat Rust バインディングの統合テスト。
//!
//! 実際に Node CLI を起動する。ファイルは `std::env::temp_dir()` の下に
//! テストごとの一意なディレクトリを作って使い、終了時に削除する。

use std::fs;
use std::path::PathBuf;
use std::sync::atomic::{AtomicU64, Ordering};

use xlcompat::{Client, Value};

static COUNTER: AtomicU64 = AtomicU64::new(0);

/// テスト用の一時ディレクトリ（Drop で削除）。
struct TempDir {
    path: PathBuf,
}

impl TempDir {
    fn new(tag: &str) -> Self {
        let mut path = std::env::temp_dir();
        path.push(format!(
            "xlcompat-rust-{}-{}-{}",
            tag,
            std::process::id(),
            COUNTER.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir_all(&path).expect("create temp dir");
        TempDir { path }
    }

    fn join(&self, name: &str) -> PathBuf {
        self.path.join(name)
    }

    /// ファイルを書き、CLI に渡す文字列パスを返す。
    fn write(&self, name: &str, contents: &str) -> String {
        let path = self.join(name);
        fs::write(&path, contents).expect("write fixture");
        path.to_str().expect("UTF-8 path").to_owned()
    }
}

impl Drop for TempDir {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.path);
    }
}

fn client() -> Client {
    Client::new()
}

fn csv() -> String {
    "name,qty\nalpha,3\nbeta,5\nalpha,4\n".to_owned()
}

// ---------------------------------------------------------------------------
// eval
// ---------------------------------------------------------------------------

#[test]
fn eval_number() {
    let value = client().eval("1+2", None, None).expect("eval");
    assert_eq!(value, Value::Num(3.0));
}

#[test]
fn eval_string_bool_null() {
    let client = client();
    assert_eq!(
        client.eval("\"hello\"", None, None).unwrap(),
        Value::Str("hello".to_owned())
    );
    assert_eq!(client.eval("TRUE", None, None).unwrap(), Value::Bool(true));
    assert_eq!(client.eval("FALSE", None, None).unwrap(), Value::Bool(false));
    assert_eq!(client.eval("\"\"", None, None).unwrap(), Value::Str(String::new()));
}

#[test]
fn eval_error_value_is_object() {
    // 数式エラーは CLI の仕様どおり { error: "#DIV/0!" } になる。
    let value = client().eval("1/0", None, None).expect("eval");
    assert_eq!(
        value.get("error").and_then(Value::as_str),
        Some("#DIV/0!")
    );
}

#[test]
fn eval_with_file_context() {
    let dir = TempDir::new("eval-file");
    let file = dir.write("a.csv", &csv());
    let value = client().eval("B2+1", Some(&file), None).expect("eval");
    assert_eq!(value, Value::Num(4.0));
}

#[test]
fn eval_with_locale() {
    // --locale はグローバルオプションとして CLI に受け付けられる。
    let client = client();
    assert_eq!(
        client.eval("1+2", None, Some("ja-JP")).unwrap(),
        Value::Num(3.0)
    );
    assert_eq!(
        client.eval("TEXT(1234.5,\"#,##0.00\")", None, Some("ja-JP")).unwrap(),
        Value::Str("1,234.50".to_owned())
    );
    // 不正なロケールはエラーになる。
    assert!(client.eval("1+2", None, Some("xx-YY")).is_err());
}

// ---------------------------------------------------------------------------
// functions / sheets / pivot
// ---------------------------------------------------------------------------

#[test]
fn functions_contains_sum() {
    let functions = client().functions().expect("functions");
    assert!(functions.iter().any(|f| f == "SUM"), "SUM not found");
    assert!(functions.iter().any(|f| f == "ABS"), "ABS not found");
    assert!(!functions.is_empty());
}

#[test]
fn sheets_of_csv() {
    let dir = TempDir::new("sheets");
    let file = dir.write("a.csv", &csv());
    assert_eq!(client().sheets(&file).unwrap(), vec!["Sheet1".to_owned()]);
}

#[test]
fn pivot_returns_json() {
    let dir = TempDir::new("pivot");
    let file = dir.write("a.csv", &csv());
    let text = client()
        .pivot(&file, &["name"], &["qty"], "sum")
        .expect("pivot");
    let value = Value::parse_json(text.trim()).expect("pivot json");
    let rows = value.as_array().expect("array");
    assert_eq!(rows.first(), Some(&Value::Array(vec![
        Value::Str("name".to_owned()),
        Value::Str("qty".to_owned()),
    ])));
    // alpha = 3 + 4 = 7, beta = 5
    let mut totals: Vec<(String, f64)> = rows[1..]
        .iter()
        .map(|row| {
            let row = row.as_array().unwrap();
            (
                row[0].as_str().unwrap().to_owned(),
                row[1].as_f64().unwrap(),
            )
        })
        .collect();
    totals.sort_by(|a, b| a.0.cmp(&b.0));
    assert_eq!(totals, vec![("alpha".to_owned(), 7.0), ("beta".to_owned(), 5.0)]);
}

// ---------------------------------------------------------------------------
// convert / recalc / diff
// ---------------------------------------------------------------------------

#[test]
fn convert_csv_to_json() {
    let dir = TempDir::new("convert");
    let src = dir.write("a.csv", &csv());
    let dst = dir.join("a.json");
    let dst = dst.to_str().unwrap();
    client().convert(&src, dst).expect("convert");
    let text = fs::read_to_string(dst).expect("read converted");
    let value = Value::parse_json(&text).expect("converted json");
    assert!(value.get("Sheet1").is_some(), "unexpected json: {text}");
}

#[test]
fn recalc_stdout_and_file() {
    let dir = TempDir::new("recalc");
    let src = dir.write("a.csv", &csv());

    let text = client().recalc(&src, None).expect("recalc stdout");
    assert!(text.contains("Sheet1!A1 = name"), "got: {text}");
    assert!(text.contains("Sheet1!B2 = 3"), "got: {text}");

    let out = dir.join("out.csv");
    let out = out.to_str().unwrap();
    let empty = client().recalc(&src, Some(out)).expect("recalc file");
    assert!(empty.is_empty(), "expected empty stdout, got {empty:?}");
    let written = fs::read_to_string(out).expect("read recalculated");
    assert!(written.contains("alpha"), "got: {written}");
}

#[test]
fn diff_two_workbooks() {
    let dir = TempDir::new("diff");
    let a = dir.write("a.csv", "x\n1\n2\n");
    let b = dir.write("b.csv", "x\n1\n3\n");
    let text = client().diff(&a, &b).expect("diff");
    assert!(text.contains("Sheet1!A3"), "got: {text}");
    assert!(text.contains("2 -> 3"), "got: {text}");
}

// ---------------------------------------------------------------------------
// encrypt / decrypt
// ---------------------------------------------------------------------------

#[test]
fn encrypt_decrypt_roundtrip() {
    let dir = TempDir::new("crypt");
    let csv = dir.write("a.csv", &csv());
    let xlsx = dir.join("a.xlsx");
    let xlsx = xlsx.to_str().unwrap();
    client().convert(&csv, xlsx).expect("convert to xlsx");

    let encrypted = dir.join("enc.xlsx");
    let encrypted = encrypted.to_str().unwrap();
    client().encrypt(xlsx, encrypted, "secret").expect("encrypt");
    assert_ne!(
        fs::read(encrypted).unwrap(),
        fs::read(xlsx).unwrap(),
        "encrypted file should differ"
    );

    let decrypted = dir.join("dec.xlsx");
    let decrypted = decrypted.to_str().unwrap();
    client()
        .decrypt(encrypted, decrypted, "secret")
        .expect("decrypt");
    assert_eq!(client().sheets(decrypted).unwrap(), vec!["Sheet1".to_owned()]);

    // 間違ったパスワードはエラーになる。
    let wrong = dir.join("wrong.xlsx");
    let error = client()
        .decrypt(encrypted, wrong.to_str().unwrap(), "wrong")
        .expect_err("wrong password must fail");
    assert!(!error.stderr.trim().is_empty(), "stderr should be captured");
}

// ---------------------------------------------------------------------------
// errors / paths / JSON parser
// ---------------------------------------------------------------------------

#[test]
fn invalid_formula_returns_error() {
    let error = client().eval("((", None, None).expect_err("parse error");
    assert!(!error.stderr.trim().is_empty());
    // Display / std::error::Error が実装されている。
    let display = error.to_string();
    assert!(display.contains("xlcompat command failed"));
    let _: &dyn std::error::Error = &error;
}

#[test]
fn missing_file_returns_error() {
    let dir = TempDir::new("missing");
    let missing = dir.join("nope.csv");
    let error = client()
        .sheets(missing.to_str().unwrap())
        .expect_err("missing file");
    assert!(!error.stderr.trim().is_empty());
}

#[test]
fn with_paths_and_windows_style_path() {
    // 空白と日本語を含むファイル名（Windows パス）でも正しく渡せる。
    let dir = TempDir::new("paths");
    let file = dir.write("テスト ファイル.csv", &csv());

    let default = client();
    let node = default.node().to_string_lossy().into_owned();
    let cli = default.cli().to_string_lossy().into_owned();
    let custom = Client::with_paths(&node, &cli);

    assert_eq!(custom.sheets(&file).unwrap(), vec!["Sheet1".to_owned()]);
    assert_eq!(custom.eval("1+1", None, None).unwrap(), Value::Num(2.0));
}

#[test]
fn json_parser_handles_escapes_and_unicode() {
    let text = r#"{"s":"a\"b\\c\/d\n\t\u3042\uD83D\uDE00","n":-1.5e2,"b":true,"z":null,"a":[1,2]}"#;
    let value = Value::parse_json(text).expect("parse");
    assert_eq!(
        value.get("s").and_then(Value::as_str),
        Some("a\"b\\c/d\n\tあ😀")
    );
    assert_eq!(value.get("n").and_then(Value::as_f64), Some(-150.0));
    assert_eq!(value.get("b"), Some(&Value::Bool(true)));
    assert_eq!(value.get("z"), Some(&Value::Null));
    assert_eq!(value.get("a").and_then(Value::as_array).map(<[Value]>::len), Some(2));
}

#[test]
fn json_parser_rejects_broken_input() {
    assert!(Value::parse_json("{").is_err());
    assert!(Value::parse_json("[1,]").is_err());
    assert!(Value::parse_json("nul").is_err());
    assert!(Value::parse_json("1 2").is_err());
}
