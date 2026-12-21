// Package xlcompat は Excel 互換計算エンジン xlcompat の Go バインディング。
//
// エンジンは Node.js 製の CLI (bin/xlcompat.ts) として動作するため、
// このパッケージは os/exec でそれを呼び出し、結果を Go の値に変換する。
//
// 使用するコマンドと CLI のパスは次の環境変数で設定できる。
//
//	XLC_NODE  node 実行ファイル (既定: "node")
//	XLC_CLI   CLI スクリプトのパス (既定: このリポジトリの bin/xlcompat.ts の絶対パス)
package xlcompat

import (
	"bytes"
	"encoding/json"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
)

// defaultNode は XLC_NODE が未設定のときに使う node コマンド。
const defaultNode = "node"

// Client は xlcompat CLI を呼び出すクライアント。
type Client struct {
	node string
	cli  string
}

// Error は CLI が非ゼロの終了コードで終了したときに返される。
type Error struct {
	// Stderr は CLI が標準エラーへ出力した内容。
	Stderr string
}

// Error は error インターフェースを実装する。
func (e *Error) Error() string {
	msg := strings.TrimSpace(e.Stderr)
	if msg == "" {
		return "xlcompat: command failed"
	}
	return msg
}

// NewClient は環境変数 XLC_NODE / XLC_CLI を反映した Client を返す。
func NewClient() *Client {
	node := os.Getenv("XLC_NODE")
	if node == "" {
		node = defaultNode
	}
	cli := os.Getenv("XLC_CLI")
	if cli == "" {
		cli = defaultCLIPath()
	}
	return &Client{node: node, cli: cli}
}

// NewClientWith は node と cli を明示して Client を返す。
// 空文字を渡した場合は NewClient と同じ既定値を使う。
func NewClientWith(node, cli string) *Client {
	if node == "" {
		node = defaultNode
	}
	if cli == "" {
		cli = defaultCLIPath()
	}
	return &Client{node: node, cli: cli}
}

// defaultCLIPath はこのリポジトリの bin/xlcompat.ts の絶対パスを求める。
// ソースから実行している場合はランタイムの呼び出し元パスを基準にし、
// 見つからない場合はカレントディレクトリの bin/xlcompat.ts にフォールバックする。
func defaultCLIPath() string {
	if _, file, _, ok := runtime.Caller(0); ok {
		candidate := filepath.Join(filepath.Dir(file), "..", "..", "bin", "xlcompat.ts")
		if abs, err := filepath.Abs(candidate); err == nil {
			if _, err := os.Stat(abs); err == nil {
				return abs
			}
		}
	}
	if wd, err := os.Getwd(); err == nil {
		candidate := filepath.Join(wd, "bin", "xlcompat.ts")
		if abs, err := filepath.Abs(candidate); err == nil {
			return abs
		}
	}
	return filepath.Join("bin", "xlcompat.ts")
}

// run は CLI を 1 回実行し、標準出力を返す。
// 失敗時は *Error を返す (標準出力も返すので呼び出し側で利用できる)。
func (c *Client) run(args ...string) (string, error) {
	cmdArgs := make([]string, 0, len(args)+1)
	cmdArgs = append(cmdArgs, c.cli)
	cmdArgs = append(cmdArgs, args...)

	cmd := exec.Command(c.node, cmdArgs...)
	var stdout, stderr bytes.Buffer
	cmd.Stdout = &stdout
	cmd.Stderr = &stderr
	if err := cmd.Run(); err != nil {
		return stdout.String(), &Error{Stderr: stderr.String()}
	}
	return stdout.String(), nil
}

// parseJSONOrString は出力を JSON として any にパースし、
// JSON でなければ (前後の空白を除いた) 文字列として返す。
func parseJSONOrString(out string) any {
	trimmed := strings.TrimSpace(out)
	if trimmed == "" {
		return ""
	}
	var value any
	if err := json.Unmarshal([]byte(trimmed), &value); err != nil {
		return trimmed
	}
	return value
}

// splitLines は改行区切りの出力を行のスライスにする (空行は除く)。
func splitLines(out string) []string {
	lines := strings.Split(strings.ReplaceAll(out, "\r\n", "\n"), "\n")
	result := make([]string, 0, len(lines))
	for _, line := range lines {
		if line != "" {
			result = append(result, line)
		}
	}
	return result
}

// Eval は数式を評価する。
// file が空でなければそのワークブックの先頭シートをコンテキストにし、
// locale が空でなければ "en-US" / "ja-JP" を適用する。
// 戻り値は JSON を any にパースしたもの (数値・文字列・真偽値・nil・
// {"error": code} のマップなど)、JSON でなければ文字列。
func (c *Client) Eval(formula, file, locale string) (any, error) {
	args := []string{"eval", formula}
	if file != "" {
		args = append(args, "--file", file)
	}
	if locale != "" {
		args = append(args, "--locale", locale)
	}
	args = append(args, "--json")
	out, err := c.run(args...)
	if err != nil {
		return nil, err
	}
	return parseJSONOrString(out), nil
}

// Convert は src を読み、拡張子で形式を判定して dst に書き出す。
func (c *Client) Convert(src, dst string) error {
	_, err := c.run("convert", src, dst)
	return err
}

// Recalc は src の全数式を再計算し、out があればそのパスに保存する。
// out が空のときは CLI の表示テキストを返し、out を指定したときは out を返す。
func (c *Client) Recalc(src, out string) (string, error) {
	args := []string{"recalc", src}
	if out != "" {
		args = append(args, "--out", out)
	}
	stdout, err := c.run(args...)
	if err != nil {
		return "", err
	}
	if out != "" {
		return out, nil
	}
	return strings.TrimRight(stdout, "\r\n"), nil
}

// Functions は実装されている数式関数の名前を返す。
func (c *Client) Functions() ([]string, error) {
	out, err := c.run("functions")
	if err != nil {
		return nil, err
	}
	return splitLines(out), nil
}

// Sheets はワークブックのシート名を返す。
func (c *Client) Sheets(file string) ([]string, error) {
	out, err := c.run("sheets", file, "--json")
	if err != nil {
		return nil, err
	}
	var names []string
	if err := json.Unmarshal([]byte(strings.TrimSpace(out)), &names); err != nil {
		return nil, fmt.Errorf("xlcompat: invalid sheets output: %w", err)
	}
	return names, nil
}

// Pivot は先頭シートのデータ (1 行目がヘッダー) をピボット集計する。
// rows / values にはヘッダー名・列文字・0 始まりの列番号を指定でき、
// fn は sum / count / average / min / max (空なら CLI 既定の sum)。
// 戻り値は CLI の JSON 出力 (行の二次元配列) をそのまま文字列で返す。
func (c *Client) Pivot(file string, rows, values []string, fn string) (string, error) {
	args := []string{"pivot", file}
	for _, row := range rows {
		args = append(args, "--row", row)
	}
	for _, value := range values {
		args = append(args, "--value", value)
	}
	if fn != "" {
		args = append(args, "--func", fn)
	}
	args = append(args, "--json")
	out, err := c.run(args...)
	if err != nil {
		return "", err
	}
	return strings.TrimRight(out, "\r\n"), nil
}

// Encrypt は src の xlsx を password で暗号化して dst に書き出す。
func (c *Client) Encrypt(src, dst, password string) error {
	_, err := c.run("encrypt", src, dst, "--password", password)
	return err
}

// Decrypt は password で暗号化された src を復号して dst に書き出す。
func (c *Client) Decrypt(src, dst, password string) error {
	_, err := c.run("decrypt", src, dst, "--password", password)
	return err
}

// Diff は 2 つのワークブックを再計算し、セル値の差分を返す。
// 差分がなければ空文字を返す。
func (c *Client) Diff(a, b string) (string, error) {
	out, err := c.run("diff", a, b)
	if err != nil {
		return "", err
	}
	return strings.TrimRight(out, "\r\n"), nil
}
