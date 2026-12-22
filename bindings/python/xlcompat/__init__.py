"""xlcompat の Python バインディング。

Node 製の CLI (``bin/xlcompat.ts``) を ``subprocess`` で呼び出す薄いラッパー。
外部パッケージには依存せず、標準ライブラリだけで動く。

    from xlcompat import XlCompat

    xl = XlCompat()
    xl.eval("=1+2")                     # -> 3
    xl.eval("=SUM(B2:B3)", file="book.xlsx")

環境変数:

    XLC_NODE  node コマンド (既定 "node")
    XLC_CLI   CLI のパス (既定: このリポジトリの bin/xlcompat.ts)
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
from pathlib import Path
from typing import Any

__all__ = ["XlCompat", "XlCompatError"]
__version__ = "0.1.1"

# xlcompat/bindings/python/xlcompat/__init__.py から見て 3 つ上がリポジトリ直下。
_DEFAULT_CLI = Path(__file__).resolve().parents[3] / "bin" / "xlcompat.ts"


def _resolve_cli() -> str:
    """CLI のパスを決める: 環境変数 > リポジトリ内 > PATH 上の xlcompat。"""
    env = os.environ.get("XLC_CLI")
    if env:
        return env
    if _DEFAULT_CLI.exists():
        return os.fspath(_DEFAULT_CLI)
    found = shutil.which("xlcompat")
    if found:
        return found
    return os.fspath(_DEFAULT_CLI)


class XlCompatError(Exception):
    """CLI が非ゼロ終了したときに投げる例外 (メッセージは stderr)。"""


class XlCompat:
    """xlcompat CLI を subprocess 経由で操作するクライアント。"""

    def __init__(self, node: str | None = None, cli: str | None = None) -> None:
        self.node = node if node is not None else os.environ.get("XLC_NODE", "node")
        if cli is not None:
            self.cli = os.fspath(cli)
        else:
            self.cli = _resolve_cli()

    def __repr__(self) -> str:  # pragma: no cover - 表示用
        return f"XlCompat(node={self.node!r}, cli={self.cli!r})"

    # ------------------------------------------------------------------ 内部
    def _run(self, args: list[Any], *, parse_json: bool = False) -> Any:
        """CLI を実行し、JSON 指定なら loads、そうでなければ stdout 文字列を返す。"""
        if not Path(self.cli).exists() and shutil.which(self.cli) is None:
            raise XlCompatError(
                f"xlcompat CLI not found at {self.cli!r}. "
                "Install it with `npm install -g xlcompat` or set XLC_CLI to bin/xlcompat.ts."
            )
        command = [self.node, self.cli, *(os.fspath(a) if isinstance(a, Path) else str(a) for a in args)]
        try:
            result = subprocess.run(
                command,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
        except FileNotFoundError as exc:
            raise XlCompatError(f"実行ファイルが見つかりません: {self.node}") from exc

        if result.returncode != 0:
            message = (result.stderr or result.stdout).strip()
            if not message:
                message = f"xlcompat が終了コード {result.returncode} で失敗しました"
            raise XlCompatError(message)

        if parse_json:
            text = result.stdout.strip()
            return json.loads(text) if text else None
        return result.stdout

    @staticmethod
    def _text(output: str) -> str:
        """末尾の改行 1 つを落とす。"""
        return output[:-1] if output.endswith("\n") else output

    # ------------------------------------------------------------------ 公開
    def eval(
        self,
        formula: str,
        file: str | None = None,
        locale: str | None = None,
    ) -> Any:
        """数式を評価する (JSON 出力なので数値/文字列/真偽/None/エラー dict)。"""
        args: list[Any] = ["eval", formula, "--json"]
        if file is not None:
            args += ["--file", file]
        if locale is not None:
            args += ["--locale", locale]
        return self._run(args, parse_json=True)

    def convert(self, src: str, dst: str) -> None:
        """形式を判定してワークブックを変換する。"""
        self._run(["convert", src, dst])

    def recalc(self, src: str, out: str | None = None) -> Any:
        """再計算する。out 指定時は保存して None、未指定は表示テキストを返す。"""
        args: list[Any] = ["recalc", src]
        if out is not None:
            args += ["--out", out]
            self._run(args)
            return None
        return self._text(self._run(args))

    def functions(self) -> list[str]:
        """実装している関数名の一覧。"""
        return [line for line in self._run(["functions"]).splitlines() if line]

    def sheets(self, file: str) -> list[str]:
        """シート名の一覧。"""
        return self._run(["sheets", file, "--json"], parse_json=True)

    def cells(self, file: str) -> Any:
        """セル一覧 (sheet/ref/value/formula の dict 配列)。"""
        return self._run(["cells", file, "--json"], parse_json=True)

    def pivot(
        self,
        file: str,
        rows: list[str],
        values: list[str],
        func: str = "sum",
    ) -> str:
        """ピボット集計したタブ区切りテキストを返す。"""
        args: list[Any] = ["pivot", file]
        for row in rows:
            args += ["--row", row]
        for value in values:
            args += ["--value", value]
        args += ["--func", func]
        return self._text(self._run(args))

    def encrypt(self, src: str, dst: str, password: str) -> None:
        """xlsx をパスワードで暗号化する。"""
        self._run(["encrypt", src, dst, "--password", password])

    def decrypt(self, src: str, dst: str, password: str) -> None:
        """パスワードで暗号化された xlsx を復号する。"""
        self._run(["decrypt", src, dst, "--password", password])

    def diff(self, a: str, b: str) -> str:
        """2 つのワークブックの再計算結果の差分テキスト。"""
        return self._text(self._run(["diff", a, b]))
