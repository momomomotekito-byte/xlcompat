"""XlCompat のユニットテスト。

    cd bindings/python && python -m unittest -v

node が無い環境では CLI 依存のテストをスキップする。
"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from xlcompat import XlCompat, XlCompatError

HAS_NODE = shutil.which(os.environ.get("XLC_NODE", "node")) is not None

CSV_TEXT = "name,qty\nalpha,1\nbeta,2\n"


@unittest.skipUnless(HAS_NODE, "node が見つかりません")
class XlCompatTest(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.tmp = Path(self._tmp.name)
        self.xl = XlCompat()

    def make_book(self, name: str = "book", text: str = CSV_TEXT) -> Path:
        """CSV を書いて convert で xlsx にする。"""
        csv = self.tmp / f"{name}.csv"
        csv.write_text(text, encoding="utf-8")
        xlsx = self.tmp / f"{name}.xlsx"
        self.xl.convert(str(csv), str(xlsx))
        return xlsx

    # ---------------------------------------------------------------- eval
    def test_eval_number(self) -> None:
        self.assertEqual(self.xl.eval("=1+2"), 3)
        self.assertEqual(self.xl.eval("SUM(1,2,3)"), 6)

    def test_eval_string(self) -> None:
        self.assertEqual(self.xl.eval('="abc"'), "abc")

    def test_eval_error_value_is_dict(self) -> None:
        self.assertEqual(self.xl.eval("=1/0"), {"error": "#DIV/0!"})

    def test_eval_with_file(self) -> None:
        book = self.make_book()
        self.assertEqual(self.xl.eval("=SUM(B2:B3)", file=str(book)), 3)

    def test_eval_missing_file_raises(self) -> None:
        missing = self.tmp / "no-such.xlsx"
        with self.assertRaises(XlCompatError) as ctx:
            self.xl.eval("=1", file=str(missing))
        self.assertTrue(str(ctx.exception))

    # ------------------------------------------------------------- convert
    def test_convert_creates_file(self) -> None:
        csv = self.tmp / "in.csv"
        csv.write_text(CSV_TEXT, encoding="utf-8")
        out = self.tmp / "out.xlsx"
        self.assertIsNone(self.xl.convert(str(csv), str(out)))
        self.assertTrue(out.is_file())

    def test_convert_accepts_path_objects(self) -> None:
        csv = self.tmp / "pathlib.csv"
        csv.write_text(CSV_TEXT, encoding="utf-8")
        out = self.tmp / "pathlib.xlsx"
        self.xl.convert(csv, out)
        self.assertTrue(out.is_file())

    def test_windows_path_with_spaces(self) -> None:
        # バックスラッシュ + 空白入りのパスが壊れないこと。
        spaced = self.tmp / "dir with space"
        spaced.mkdir()
        csv = spaced / "book one.csv"
        csv.write_text(CSV_TEXT, encoding="utf-8")
        xlsx = spaced / "book one.xlsx"
        self.xl.convert(str(csv), str(xlsx))
        self.assertEqual(self.xl.sheets(str(xlsx)), ["Sheet1"])
        self.assertEqual(self.xl.eval("=SUM(B2:B3)", file=str(xlsx)), 3)

    # --------------------------------------------------------------- 読み取り
    def test_sheets(self) -> None:
        self.assertEqual(self.xl.sheets(str(self.make_book())), ["Sheet1"])

    def test_cells(self) -> None:
        cells = self.xl.cells(str(self.make_book()))
        self.assertIsInstance(cells, list)
        first = cells[0]
        self.assertEqual(first["sheet"], "Sheet1")
        self.assertEqual(first["ref"], "A1")
        self.assertEqual(first["value"], "name")
        self.assertIsNone(first["formula"])

    def test_functions(self) -> None:
        funcs = self.xl.functions()
        self.assertIsInstance(funcs, list)
        self.assertIn("SUM", funcs)
        self.assertIn("IF", funcs)

    # ---------------------------------------------------------------- recalc
    def test_recalc_returns_text(self) -> None:
        text = self.xl.recalc(str(self.make_book()))
        self.assertIn("Sheet1!A1 = name", text)

    def test_recalc_with_out(self) -> None:
        book = self.make_book()
        out = self.tmp / "recalc.xlsx"
        self.assertIsNone(self.xl.recalc(str(book), out=str(out)))
        self.assertTrue(out.is_file())

    # ----------------------------------------------------------------- pivot
    def test_pivot(self) -> None:
        book = self.make_book("pivot", "region,amount\neast,10\nwest,20\neast,5\n")
        text = self.xl.pivot(str(book), rows=["region"], values=["amount"])
        lines = text.splitlines()
        self.assertEqual(lines[0], "region\tamount")
        self.assertIn("east\t15", lines)
        self.assertIn("west\t20", lines)

    def test_pivot_count(self) -> None:
        book = self.make_book("count", "region,amount\neast,10\nwest,20\neast,5\n")
        text = self.xl.pivot(str(book), rows=["region"], values=["amount"], func="count")
        self.assertIn("east\t2", text.splitlines())

    # ------------------------------------------------------------ 暗号化
    def test_encrypt_decrypt_roundtrip(self) -> None:
        book = self.make_book()
        enc = self.tmp / "enc.xlsx"
        dec = self.tmp / "dec.xlsx"
        self.xl.encrypt(str(book), str(enc), "secret")
        self.xl.decrypt(str(enc), str(dec), "secret")
        self.assertEqual(self.xl.sheets(str(dec)), ["Sheet1"])

    def test_decrypt_wrong_password_raises(self) -> None:
        book = self.make_book()
        enc = self.tmp / "enc2.xlsx"
        self.xl.encrypt(str(book), str(enc), "secret")
        with self.assertRaises(XlCompatError):
            self.xl.decrypt(str(enc), str(self.tmp / "bad.xlsx"), "wrong")

    # ------------------------------------------------------------------ diff
    def test_diff_same_file_is_empty(self) -> None:
        book = self.make_book()
        self.assertEqual(self.xl.diff(str(book), str(book)), "")

    def test_diff_detects_changes(self) -> None:
        a = self.make_book("a", CSV_TEXT)
        b = self.make_book("b", "name,qty\nalpha,1\nbeta,99\n")
        text = self.xl.diff(str(a), str(b))
        self.assertIn("Sheet1!B3", text)
        self.assertIn("->", text)

    # ------------------------------------------------------- 設定・例外
    def test_env_overrides(self) -> None:
        with mock.patch.dict(os.environ, {"XLC_NODE": "node", "XLC_CLI": "custom/cli.ts"}):
            xl = XlCompat()
        self.assertEqual(xl.node, "node")
        self.assertEqual(xl.cli, "custom/cli.ts")

    def test_constructor_overrides_env(self) -> None:
        xl = XlCompat(node="mynode", cli="mycli.ts")
        self.assertEqual(xl.node, "mynode")
        self.assertEqual(xl.cli, "mycli.ts")

    def test_missing_node_raises(self) -> None:
        xl = XlCompat(node="definitely-not-a-real-node-binary")
        with self.assertRaises(XlCompatError):
            xl.eval("=1+1")


if __name__ == "__main__":
    unittest.main()
