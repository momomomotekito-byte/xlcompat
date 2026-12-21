package xlcompat

import (
	"bytes"
	"encoding/json"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
)

// newTestClient は node の存在を確認し、既定設定の Client を返す。
func newTestClient(t *testing.T) *Client {
	t.Helper()
	c := NewClient()
	if _, err := exec.LookPath(c.node); err != nil {
		t.Skipf("node が見つかりません (%s): %v", c.node, err)
	}
	if _, err := os.Stat(c.cli); err != nil {
		t.Fatalf("CLI が見つかりません (%s): %v", c.cli, err)
	}
	return c
}

// workDir はスペースを含む一時ディレクトリを作り、Windows のパス処理も検証する。
func workDir(t *testing.T) string {
	t.Helper()
	dir := filepath.Join(t.TempDir(), "with space")
	if err := os.MkdirAll(dir, 0o755); err != nil {
		t.Fatalf("MkdirAll: %v", err)
	}
	return dir
}

func writeFile(t *testing.T, path, content string) {
	t.Helper()
	if err := os.WriteFile(path, []byte(content), 0o644); err != nil {
		t.Fatalf("WriteFile(%s): %v", path, err)
	}
}

const sampleCSV = "region,amount\nEast,10\nWest,20\nEast,5\n"

func TestNewClient(t *testing.T) {
	c := NewClient()
	if c.node == "" {
		t.Fatal("node が空です")
	}
	if !filepath.IsAbs(c.cli) {
		t.Fatalf("CLI パスが絶対パスではありません: %s", c.cli)
	}
	if _, err := os.Stat(c.cli); err != nil {
		t.Fatalf("CLI が存在しません: %v", err)
	}
}

func TestNewClientWith(t *testing.T) {
	base := newTestClient(t)
	c := NewClientWith("node", base.cli)
	if c.node != "node" || c.cli != base.cli {
		t.Fatalf("NewClientWith = {%q, %q}, want {%q, %q}", c.node, c.cli, "node", base.cli)
	}
	// 空文字は既定値にフォールバックする。
	d := NewClientWith("", "")
	if d.node != "node" || d.cli == "" {
		t.Fatalf("NewClientWith(\"\", \"\") = {%q, %q}", d.node, d.cli)
	}
}

func TestEval(t *testing.T) {
	c := newTestClient(t)
	got, err := c.Eval("1+2", "", "")
	if err != nil {
		t.Fatalf("Eval: %v", err)
	}
	if num, ok := got.(float64); !ok || num != 3 {
		t.Fatalf("Eval(1+2) = %#v, want 3", got)
	}

	// 文字列結果は JSON 文字列として返る。
	got, err = c.Eval(`"hello"`, "", "")
	if err != nil {
		t.Fatalf("Eval: %v", err)
	}
	if s, ok := got.(string); !ok || s != "hello" {
		t.Fatalf(`Eval("hello") = %#v, want "hello"`, got)
	}
}

func TestEvalWithFileAndLocale(t *testing.T) {
	c := newTestClient(t)
	dir := workDir(t)
	csv := filepath.Join(dir, "data.csv")
	writeFile(t, csv, sampleCSV)

	got, err := c.Eval("B2+B3", csv, "ja-JP")
	if err != nil {
		t.Fatalf("Eval: %v", err)
	}
	if num, ok := got.(float64); !ok || num != 30 {
		t.Fatalf("Eval(B2+B3) = %#v, want 30", got)
	}
}

func TestFunctions(t *testing.T) {
	c := newTestClient(t)
	fns, err := c.Functions()
	if err != nil {
		t.Fatalf("Functions: %v", err)
	}
	if len(fns) == 0 {
		t.Fatal("関数一覧が空です")
	}
	found := false
	for _, fn := range fns {
		if fn == "SUM" {
			found = true
			break
		}
	}
	if !found {
		t.Fatalf("SUM が関数一覧にありません (先頭: %v)", fns[:3])
	}
}

func TestConvertAndSheets(t *testing.T) {
	c := newTestClient(t)
	dir := workDir(t)
	csv := filepath.Join(dir, "data.csv")
	xlsx := filepath.Join(dir, "data.xlsx")
	writeFile(t, csv, sampleCSV)

	if err := c.Convert(csv, xlsx); err != nil {
		t.Fatalf("Convert: %v", err)
	}
	if _, err := os.Stat(xlsx); err != nil {
		t.Fatalf("変換結果がありません: %v", err)
	}

	sheets, err := c.Sheets(xlsx)
	if err != nil {
		t.Fatalf("Sheets: %v", err)
	}
	if len(sheets) != 1 || sheets[0] != "Sheet1" {
		t.Fatalf("Sheets = %v, want [Sheet1]", sheets)
	}

	// xlsx -> json 変換も確認する。
	jsonPath := filepath.Join(dir, "data.json")
	if err := c.Convert(xlsx, jsonPath); err != nil {
		t.Fatalf("Convert to json: %v", err)
	}
	raw, err := os.ReadFile(jsonPath)
	if err != nil {
		t.Fatalf("ReadFile: %v", err)
	}
	var parsed any
	if err := json.Unmarshal(raw, &parsed); err != nil {
		t.Fatalf("json 出力が不正です: %v\n%s", err, raw)
	}
}

func TestRecalc(t *testing.T) {
	c := newTestClient(t)
	dir := workDir(t)
	csv := filepath.Join(dir, "data.csv")
	xlsx := filepath.Join(dir, "data.xlsx")
	out := filepath.Join(dir, "recalc.csv")
	writeFile(t, csv, sampleCSV)
	if err := c.Convert(csv, xlsx); err != nil {
		t.Fatalf("Convert: %v", err)
	}

	got, err := c.Recalc(xlsx, out)
	if err != nil {
		t.Fatalf("Recalc: %v", err)
	}
	if got != out {
		t.Fatalf("Recalc の戻り値 = %q, want %q", got, out)
	}
	raw, err := os.ReadFile(out)
	if err != nil {
		t.Fatalf("再計算結果がありません: %v", err)
	}
	if !strings.Contains(string(raw), "East,10") {
		t.Fatalf("再計算結果に期待値がありません:\n%s", raw)
	}

	// --out なしは表示テキストを返す。
	text, err := c.Recalc(xlsx, "")
	if err != nil {
		t.Fatalf("Recalc(no out): %v", err)
	}
	if !strings.Contains(text, "Sheet1!A1") {
		t.Fatalf("表示テキストにセルがありません: %q", text)
	}
}

func TestPivot(t *testing.T) {
	c := newTestClient(t)
	dir := workDir(t)
	csv := filepath.Join(dir, "data.csv")
	writeFile(t, csv, sampleCSV)

	out, err := c.Pivot(csv, []string{"region"}, []string{"amount"}, "sum")
	if err != nil {
		t.Fatalf("Pivot: %v", err)
	}
	var rows [][]any
	if err := json.Unmarshal([]byte(out), &rows); err != nil {
		t.Fatalf("Pivot の JSON が不正です: %v\n%s", err, out)
	}
	if len(rows) < 2 {
		t.Fatalf("Pivot の行数が足りません: %v", rows)
	}
	east := false
	for _, row := range rows[1:] {
		if row[0] == "East" && row[1] == float64(15) {
			east = true
		}
	}
	if !east {
		t.Fatalf("East の合計 15 がありません: %v", rows)
	}
}

func TestEncryptDecrypt(t *testing.T) {
	c := newTestClient(t)
	dir := workDir(t)
	csv := filepath.Join(dir, "data.csv")
	xlsx := filepath.Join(dir, "data.xlsx")
	enc := filepath.Join(dir, "encrypted.xlsx")
	dec := filepath.Join(dir, "decrypted.xlsx")
	writeFile(t, csv, sampleCSV)
	if err := c.Convert(csv, xlsx); err != nil {
		t.Fatalf("Convert: %v", err)
	}
	if err := c.Encrypt(xlsx, enc, "secret"); err != nil {
		t.Fatalf("Encrypt: %v", err)
	}
	if err := c.Decrypt(enc, dec, "secret"); err != nil {
		t.Fatalf("Decrypt: %v", err)
	}

	original, err := os.ReadFile(xlsx)
	if err != nil {
		t.Fatalf("ReadFile: %v", err)
	}
	restored, err := os.ReadFile(dec)
	if err != nil {
		t.Fatalf("ReadFile: %v", err)
	}
	if !bytes.Equal(original, restored) {
		t.Fatal("復号結果が元のファイルと一致しません")
	}

	// 誤ったパスワードは *Error になる。
	err = c.Decrypt(enc, filepath.Join(dir, "bad.xlsx"), "wrong")
	if err == nil {
		t.Fatal("誤ったパスワードでエラーになりませんでした")
	}
	var xerr *Error
	if !errors.As(err, &xerr) {
		t.Fatalf("エラー型 = %T, want *Error", err)
	}
}

func TestDiff(t *testing.T) {
	c := newTestClient(t)
	dir := workDir(t)
	a := filepath.Join(dir, "a.csv")
	b := filepath.Join(dir, "b.csv")
	writeFile(t, a, sampleCSV)
	writeFile(t, b, "region,amount\nEast,10\nWest,99\nEast,5\n")

	out, err := c.Diff(a, b)
	if err != nil {
		t.Fatalf("Diff: %v", err)
	}
	if !strings.Contains(out, "Sheet1!B3") || !strings.Contains(out, "->") {
		t.Fatalf("差分の内容が期待と違います: %q", out)
	}

	same, err := c.Diff(a, a)
	if err != nil {
		t.Fatalf("Diff(same): %v", err)
	}
	if same != "" {
		t.Fatalf("同一ファイルの差分 = %q, want 空", same)
	}
}

func TestError(t *testing.T) {
	c := newTestClient(t)
	_, err := c.Sheets(filepath.Join(t.TempDir(), "missing.xlsx"))
	if err == nil {
		t.Fatal("存在しないファイルでエラーになりませんでした")
	}
	var xerr *Error
	if !errors.As(err, &xerr) {
		t.Fatalf("エラー型 = %T, want *Error", err)
	}
	if strings.TrimSpace(xerr.Stderr) == "" {
		t.Fatal("Stderr が空です")
	}
	if !strings.Contains(xerr.Error(), "error:") {
		t.Fatalf("Error() = %q", xerr.Error())
	}
}
