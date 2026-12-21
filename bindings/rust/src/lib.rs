//! xlcompat の Rust バインディング。
//!
//! 計算エンジン本体は Node 製の CLI (`bin/xlcompat.ts`) なので、このクレートは
//! [`std::process::Command`] でそれを起動し、標準出力を解析して結果を返す。
//!
//! - 実行する node コマンド: 環境変数 `XLC_NODE`（既定 `"node"`）
//! - 実行する CLI のパス: 環境変数 `XLC_CLI`
//!   （既定はこのリポジトリの `<root>/bin/xlcompat.ts` の絶対パス）
//!
//! 外部 crate には一切依存しない（JSON パーサも自前実装）。
//!
//! # 例
//!
//! ```
//! use xlcompat::{Client, Value};
//!
//! let client = Client::new();
//! let value = client.eval("1+2", None, None).unwrap();
//! assert_eq!(value, Value::Num(3.0));
//! ```

use std::collections::BTreeMap;
use std::env;
use std::ffi::{OsStr, OsString};
use std::fmt;
use std::path::{Component, Path, PathBuf};
use std::process::{Command, Stdio};

// ---------------------------------------------------------------------------
// Error
// ---------------------------------------------------------------------------

/// CLI の実行に失敗したときのエラー。
///
/// `stderr` には CLI が出力したエラーメッセージ（または起動失敗・JSON 解析失敗の
/// 説明）がそのまま入る。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Error {
    /// CLI の標準エラー出力（失敗時）。
    pub stderr: String,
}

impl Error {
    fn new(message: impl Into<String>) -> Self {
        Error {
            stderr: message.into(),
        }
    }
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let text = self.stderr.trim_end();
        if text.is_empty() {
            write!(f, "xlcompat command failed")
        } else {
            write!(f, "xlcompat command failed: {text}")
        }
    }
}

impl std::error::Error for Error {}

// ---------------------------------------------------------------------------
// Value + minimal JSON parser
// ---------------------------------------------------------------------------

/// CLI の `--json` 出力を表す値。
#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    /// JSON の `null`。
    Null,
    /// JSON の `true` / `false`。
    Bool(bool),
    /// JSON の数値（整数も `f64` で保持する）。
    Num(f64),
    /// JSON の文字列。
    Str(String),
    /// JSON の配列。
    Array(Vec<Value>),
    /// JSON のオブジェクト。キーはソート済み（`BTreeMap`）。
    Object(BTreeMap<String, Value>),
}

impl Value {
    /// 文字列なら中身を返す。
    pub fn as_str(&self) -> Option<&str> {
        match self {
            Value::Str(s) => Some(s),
            _ => None,
        }
    }

    /// 数値なら返す。
    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Value::Num(n) => Some(*n),
            _ => None,
        }
    }

    /// 真偽値なら返す。
    pub fn as_bool(&self) -> Option<bool> {
        match self {
            Value::Bool(b) => Some(*b),
            _ => None,
        }
    }

    /// 配列ならスライスを返す。
    pub fn as_array(&self) -> Option<&[Value]> {
        match self {
            Value::Array(items) => Some(items),
            _ => None,
        }
    }

    /// オブジェクトならマップを返す。
    pub fn as_object(&self) -> Option<&BTreeMap<String, Value>> {
        match self {
            Value::Object(map) => Some(map),
            _ => None,
        }
    }

    /// オブジェクトのキーを取り出す。
    pub fn get(&self, key: &str) -> Option<&Value> {
        self.as_object().and_then(|map| map.get(key))
    }

    /// `null` かどうか。
    pub fn is_null(&self) -> bool {
        matches!(self, Value::Null)
    }

    /// CLI の `--json` 出力文字列をパースする。
    pub fn parse_json(text: &str) -> Result<Value, Error> {
        let mut parser = JsonParser {
            bytes: text.as_bytes(),
            pos: 0,
        };
        parser.skip_ws();
        let value = parser.parse_value()?;
        parser.skip_ws();
        if parser.pos != parser.bytes.len() {
            return Err(Error::new(format!(
                "invalid JSON in CLI output: trailing characters at byte {}",
                parser.pos
            )));
        }
        Ok(value)
    }
}

/// 自前の再帰下降 JSON パーサ（約 150 行）。
struct JsonParser<'a> {
    bytes: &'a [u8],
    pos: usize,
}

impl<'a> JsonParser<'a> {
    fn err<T>(&self, message: &str) -> Result<T, Error> {
        Err(Error::new(format!(
            "invalid JSON in CLI output at byte {}: {}",
            self.pos, message
        )))
    }

    fn peek(&self) -> Option<u8> {
        self.bytes.get(self.pos).copied()
    }

    fn bump(&mut self) -> Option<u8> {
        let byte = self.peek();
        if byte.is_some() {
            self.pos += 1;
        }
        byte
    }

    fn skip_ws(&mut self) {
        while matches!(self.peek(), Some(b' ' | b'\t' | b'\n' | b'\r')) {
            self.pos += 1;
        }
    }

    fn expect_literal(&mut self, literal: &str) -> Result<(), Error> {
        if self.bytes[self.pos..].starts_with(literal.as_bytes()) {
            self.pos += literal.len();
            Ok(())
        } else {
            self.err(&format!("expected `{literal}`"))
        }
    }

    fn parse_value(&mut self) -> Result<Value, Error> {
        match self.peek() {
            Some(b'n') => {
                self.expect_literal("null")?;
                Ok(Value::Null)
            }
            Some(b't') => {
                self.expect_literal("true")?;
                Ok(Value::Bool(true))
            }
            Some(b'f') => {
                self.expect_literal("false")?;
                Ok(Value::Bool(false))
            }
            Some(b'"') => Ok(Value::Str(self.parse_string()?)),
            Some(b'[') => self.parse_array(),
            Some(b'{') => self.parse_object(),
            Some(b'-' | b'0'..=b'9') => self.parse_number(),
            Some(_) => self.err("unexpected character"),
            None => self.err("unexpected end of input"),
        }
    }

    fn parse_array(&mut self) -> Result<Value, Error> {
        self.bump(); // '['
        let mut items = Vec::new();
        self.skip_ws();
        if self.peek() == Some(b']') {
            self.bump();
            return Ok(Value::Array(items));
        }
        loop {
            self.skip_ws();
            items.push(self.parse_value()?);
            self.skip_ws();
            match self.bump() {
                Some(b',') => continue,
                Some(b']') => return Ok(Value::Array(items)),
                _ => return self.err("expected `,` or `]`"),
            }
        }
    }

    fn parse_object(&mut self) -> Result<Value, Error> {
        self.bump(); // '{'
        let mut map = BTreeMap::new();
        self.skip_ws();
        if self.peek() == Some(b'}') {
            self.bump();
            return Ok(Value::Object(map));
        }
        loop {
            self.skip_ws();
            if self.peek() != Some(b'"') {
                return self.err("expected object key string");
            }
            let key = self.parse_string()?;
            self.skip_ws();
            if self.bump() != Some(b':') {
                return self.err("expected `:`");
            }
            self.skip_ws();
            let value = self.parse_value()?;
            map.insert(key, value);
            self.skip_ws();
            match self.bump() {
                Some(b',') => continue,
                Some(b'}') => return Ok(Value::Object(map)),
                _ => return self.err("expected `,` or `}`"),
            }
        }
    }

    fn parse_number(&mut self) -> Result<Value, Error> {
        let start = self.pos;
        if self.peek() == Some(b'-') {
            self.bump();
        }
        while matches!(self.peek(), Some(b'0'..=b'9')) {
            self.bump();
        }
        if self.peek() == Some(b'.') {
            self.bump();
            while matches!(self.peek(), Some(b'0'..=b'9')) {
                self.bump();
            }
        }
        if matches!(self.peek(), Some(b'e' | b'E')) {
            self.bump();
            if matches!(self.peek(), Some(b'+' | b'-')) {
                self.bump();
            }
            while matches!(self.peek(), Some(b'0'..=b'9')) {
                self.bump();
            }
        }
        let text = std::str::from_utf8(&self.bytes[start..self.pos])
            .map_err(|_| Error::new("invalid JSON number"))?;
        text.parse::<f64>()
            .map(Value::Num)
            .map_err(|_| Error::new(format!("invalid JSON number: {text}")))
    }

    fn parse_string(&mut self) -> Result<String, Error> {
        self.bump(); // '"'
        let mut out = String::new();
        loop {
            match self.bump() {
                None => return self.err("unterminated string"),
                Some(b'"') => return Ok(out),
                Some(b'\\') => match self.bump() {
                    Some(b'"') => out.push('"'),
                    Some(b'\\') => out.push('\\'),
                    Some(b'/') => out.push('/'),
                    Some(b'b') => out.push('\u{0008}'),
                    Some(b'f') => out.push('\u{000c}'),
                    Some(b'n') => out.push('\n'),
                    Some(b'r') => out.push('\r'),
                    Some(b't') => out.push('\t'),
                    Some(b'u') => {
                        let first = self.parse_hex4()?;
                        let ch = if (0xD800..=0xDBFF).contains(&first) {
                            // サロゲートペア
                            if self.bump() != Some(b'\\') || self.bump() != Some(b'u') {
                                return self.err("unpaired high surrogate");
                            }
                            let second = self.parse_hex4()?;
                            if !(0xDC00..=0xDFFF).contains(&second) {
                                return self.err("invalid low surrogate");
                            }
                            let code = 0x10000
                                + ((u32::from(first) - 0xD800) << 10)
                                + (u32::from(second) - 0xDC00);
                            char::from_u32(code).unwrap_or('\u{FFFD}')
                        } else {
                            char::from_u32(u32::from(first)).unwrap_or('\u{FFFD}')
                        };
                        out.push(ch);
                    }
                    _ => return self.err("invalid escape sequence"),
                },
                Some(byte) => {
                    // UTF-8 マルチバイト列はまとめて取り込む
                    let width = utf8_width(byte);
                    let start = self.pos - 1;
                    let end = start + width;
                    if width == 0 || end > self.bytes.len() {
                        return self.err("invalid UTF-8 in string");
                    }
                    self.pos = end;
                    let chunk = std::str::from_utf8(&self.bytes[start..end])
                        .map_err(|_| Error::new("invalid UTF-8 in CLI output"))?;
                    out.push_str(chunk);
                }
            }
        }
    }

    fn parse_hex4(&mut self) -> Result<u16, Error> {
        let mut value: u16 = 0;
        for _ in 0..4 {
            let digit = match self.bump() {
                Some(b @ b'0'..=b'9') => u16::from(b - b'0'),
                Some(b @ b'a'..=b'f') => u16::from(b - b'a') + 10,
                Some(b @ b'A'..=b'F') => u16::from(b - b'A') + 10,
                _ => return self.err("invalid \\u escape"),
            };
            value = value * 16 + digit;
        }
        Ok(value)
    }
}

fn utf8_width(first: u8) -> usize {
    match first {
        0x00..=0x7F => 1,
        0xC0..=0xDF => 2,
        0xE0..=0xEF => 3,
        0xF0..=0xF7 => 4,
        _ => 0,
    }
}

// ---------------------------------------------------------------------------
// Client
// ---------------------------------------------------------------------------

/// xlcompat CLI を呼び出すクライアント。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Client {
    node: OsString,
    cli: PathBuf,
}

impl Default for Client {
    fn default() -> Self {
        Client::new()
    }
}

impl Client {
    /// 環境変数から設定を読んでクライアントを作る。
    ///
    /// - `XLC_NODE`（既定 `"node"`）
    /// - `XLC_CLI`（既定はこのリポジトリの `bin/xlcompat.ts` の絶対パス）
    pub fn new() -> Client {
        let node = env::var_os("XLC_NODE").unwrap_or_else(|| OsString::from("node"));
        let cli = env::var_os("XLC_CLI")
            .map(PathBuf::from)
            .unwrap_or_else(default_cli_path);
        Client { node, cli }
    }

    /// node コマンドと CLI のパスを明示してクライアントを作る。
    pub fn with_paths(node: &str, cli: &str) -> Client {
        Client {
            node: OsString::from(node),
            cli: PathBuf::from(cli),
        }
    }

    /// 使用する node コマンド。
    pub fn node(&self) -> &OsStr {
        &self.node
    }

    /// 使用する CLI のパス。
    pub fn cli(&self) -> &Path {
        &self.cli
    }

    /// 数式を評価する。
    ///
    /// `file` を指定すると、そのワークブックの先頭シートをコンテキストにする。
    /// `locale` は `"en-US"` か `"ja-JP"`（`None` なら CLI の既定）。
    ///
    /// 戻り値は `--json` 出力のパース結果。数式エラー（`#DIV/0!` など）は
    /// `Err` ではなく `Value::Object` の `error` キーとして返る。
    pub fn eval(
        &self,
        formula: &str,
        file: Option<&str>,
        locale: Option<&str>,
    ) -> Result<Value, Error> {
        let mut args: Vec<OsString> = vec!["eval".into(), formula.into(), "--json".into()];
        if let Some(file) = file {
            args.push("--file".into());
            args.push(file.into());
        }
        if let Some(locale) = locale {
            args.push("--locale".into());
            args.push(locale.into());
        }
        let stdout = self.run(&args)?;
        Value::parse_json(stdout.trim())
    }

    /// ワークブックを別形式に変換する（拡張子で形式を判定）。
    pub fn convert(&self, src: &str, dst: &str) -> Result<(), Error> {
        self.run(&["convert".into(), src.into(), dst.into()])?;
        Ok(())
    }

    /// ワークブックを再計算する。
    ///
    /// `out` を指定するとそのパスへ保存し、戻り値は空文字列。
    /// `None` なら `"Sheet1!A1 = 123"` 形式のテキストを返す。
    pub fn recalc(&self, src: &str, out: Option<&str>) -> Result<String, Error> {
        let mut args: Vec<OsString> = vec!["recalc".into(), src.into()];
        if let Some(out) = out {
            args.push("--out".into());
            args.push(out.into());
        }
        self.run(&args)
    }

    /// 実装している関数名の一覧（ソート済み）。
    pub fn functions(&self) -> Result<Vec<String>, Error> {
        let stdout = self.run(&["functions".into()])?;
        Ok(stdout
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty())
            .map(str::to_owned)
            .collect())
    }

    /// ワークブックのシート名一覧。
    pub fn sheets(&self, file: &str) -> Result<Vec<String>, Error> {
        let stdout = self.run(&["sheets".into(), file.into(), "--json".into()])?;
        match Value::parse_json(stdout.trim())? {
            Value::Array(items) => items
                .into_iter()
                .map(|item| match item {
                    Value::Str(name) => Ok(name),
                    other => Err(Error::new(format!(
                        "unexpected sheet entry in CLI output: {other:?}"
                    ))),
                })
                .collect(),
            other => Err(Error::new(format!(
                "unexpected sheets output in CLI: {other:?}"
            ))),
        }
    }

    /// 先頭シートのデータをピボット集計する。
    ///
    /// `rows` は行フィールド、`values` は集計フィールド、`func` は
    /// `"sum" | "count" | "average" | "min" | "max"`。
    /// 戻り値は CLI の `--json` 出力（2 次元配列の JSON 文字列）。
    pub fn pivot(
        &self,
        file: &str,
        rows: &[&str],
        values: &[&str],
        func: &str,
    ) -> Result<String, Error> {
        let mut args: Vec<OsString> = vec!["pivot".into(), file.into()];
        for row in rows {
            args.push("--row".into());
            args.push((*row).into());
        }
        for value in values {
            args.push("--value".into());
            args.push((*value).into());
        }
        args.push("--func".into());
        args.push(func.into());
        args.push("--json".into());
        self.run(&args)
    }

    /// xlsx をパスワードで暗号化する。
    pub fn encrypt(&self, src: &str, dst: &str, password: &str) -> Result<(), Error> {
        self.run(&[
            "encrypt".into(),
            src.into(),
            dst.into(),
            "--password".into(),
            password.into(),
        ])?;
        Ok(())
    }

    /// パスワードで暗号化された xlsx を復号する。
    pub fn decrypt(&self, src: &str, dst: &str, password: &str) -> Result<(), Error> {
        self.run(&[
            "decrypt".into(),
            src.into(),
            dst.into(),
            "--password".into(),
            password.into(),
        ])?;
        Ok(())
    }

    /// 2 つのワークブックを再計算し、セル値の差分テキストを返す。
    pub fn diff(&self, a: &str, b: &str) -> Result<String, Error> {
        self.run(&["diff".into(), a.into(), b.into()])
    }

    /// CLI を 1 回実行し、成功時の標準出力を返す。
    ///
    /// 引数はシェルを介さず `Command::arg` で渡すので、空白・日本語・
    /// バックスラッシュを含む Windows パスもそのまま扱える。
    fn run(&self, args: &[OsString]) -> Result<String, Error> {
        let mut command = Command::new(&self.node);
        command
            .arg(&self.cli)
            .args(args)
            .stdin(Stdio::null())
            .stdout(Stdio::piped())
            .stderr(Stdio::piped());

        // Windows でコンソールウィンドウが一瞬出ないようにする。
        #[cfg(windows)]
        {
            use std::os::windows::process::CommandExt;
            const CREATE_NO_WINDOW: u32 = 0x0800_0000;
            command.creation_flags(CREATE_NO_WINDOW);
        }

        let output = command.output().map_err(|error| {
            Error::new(format!(
                "failed to run `{} {}`: {}",
                self.node.to_string_lossy(),
                self.cli.display(),
                error
            ))
        })?;

        let stdout = String::from_utf8_lossy(&output.stdout).into_owned();
        if output.status.success() {
            return Ok(stdout);
        }

        let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
        if !stderr.trim().is_empty() {
            Err(Error { stderr })
        } else if !stdout.trim().is_empty() {
            Err(Error::new(format!(
                "xlcompat exited with {}: {}",
                output.status,
                stdout.trim()
            )))
        } else {
            Err(Error::new(format!(
                "xlcompat exited with no output ({})",
                output.status
            )))
        }
    }
}

/// リポジトリ内の `bin/xlcompat.ts` の絶対パス（字句的に正規化）。
fn default_cli_path() -> PathBuf {
    let manifest = Path::new(env!("CARGO_MANIFEST_DIR"));
    normalize(&manifest.join("..").join("..").join("bin").join("xlcompat.ts"))
}

/// `.` と `..` を字句的に畳む（ファイルシステムには触れない）。
///
/// `std::fs::canonicalize` は Windows で `\\?\` 接頭辞を付けるため、
/// Node に渡すパスとしては避けている。
fn normalize(path: &Path) -> PathBuf {
    let mut out = PathBuf::new();
    for component in path.components() {
        match component {
            Component::CurDir => {}
            Component::ParentDir => {
                out.pop();
            }
            other => out.push(other.as_os_str()),
        }
    }
    out
}
