"""sales_report_tool の自動テスト。

実行方法（どちらでも可）:
    py -m unittest discover -s tests -v
    py -m pytest tests -v   （pytest が入っている場合）
"""

from __future__ import annotations

import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import build_monthly_report as tool  # noqa: E402
from openpyxl import load_workbook  # noqa: E402


class TestNormalize(unittest.TestCase):
    def test_normalize_text_fullwidth_and_spaces(self):
        self.assertEqual(tool.normalize_text("　ＳＨＩＢＵＹＡ　店 "), "SHIBUYA 店")
        self.assertEqual(tool.normalize_text(None), "")
        self.assertEqual(tool.normalize_text(float("nan")), "")

    def test_parse_number_variants(self):
        self.assertEqual(tool.parse_number("¥1,200"), 1200)
        self.assertEqual(tool.parse_number("１，８００円"), 1800)
        self.assertEqual(tool.parse_number(" 42 "), 42)
        self.assertIsNone(tool.parse_number(""))
        self.assertIsNone(tool.parse_number("-"))
        self.assertIsNone(tool.parse_number("abc"))

    def test_parse_date_variants(self):
        expected = date(2026, 12, 1)
        for text in ("2026-12-01", "2026/12/01", "2026.12.01", "2026年12月1日", "20261201"):
            self.assertEqual(tool.parse_date(text), expected, text)
        self.assertEqual(tool.parse_date("2026/12/01 10:30"), expected)
        self.assertIsNone(tool.parse_date("2026/13/40"))
        self.assertIsNone(tool.parse_date(""))


class TestCollectRows(unittest.TestCase):
    def setUp(self):
        self.config = tool.load_config()
        self.tmp = tempfile.TemporaryDirectory()
        self.input_dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def write_csv(self, name: str, text: str) -> None:
        (self.input_dir / name).write_text(text, encoding="utf-8-sig")

    def test_duplicate_and_invalid_rows_go_to_error_log(self):
        self.write_csv(
            "a.csv",
            "日付,店舗,商品名,数量,単価,金額\n"
            "2026/12/01,渋谷,マグ,2,1200,2400\n"
            '2026-12-01,渋谷店,マグカップ,2,"¥1,200","2,400"\n'  # 正規化後は完全重複
            "2026/12/02,新宿,紅茶,,1800,\n"  # 数量が空
            "2026/12/03,池袋,トート,1,3000,9999\n"  # 金額不一致
            ",,,,,\n",  # 空欄行は静かにスキップ
        )
        rows, errors = tool.collect_rows(self.config, self.input_dir)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["store"], "渋谷店")
        self.assertEqual(rows[0]["product"], "マグカップ")
        self.assertEqual(rows[0]["amount"], 2400)
        reasons = [e["reason"] for e in errors]
        self.assertEqual(len(errors), 3)
        self.assertTrue(any("完全重複" in r for r in reasons))
        self.assertTrue(any("数量" in r for r in reasons))
        self.assertTrue(any("合いません" in r for r in reasons))

    def test_unsupported_and_broken_files_do_not_stop_processing(self):
        self.write_csv(
            "ok.csv",
            "日付,店舗,商品名,数量,単価,金額\n2026/12/01,渋谷,マグ,1,1200,1200\n",
        )
        (self.input_dir / "memo.txt").write_text("メモ", encoding="utf-8")
        (self.input_dir / "broken.xlsx").write_bytes(b"this is not an excel file")
        rows, errors = tool.collect_rows(self.config, self.input_dir)
        self.assertEqual(len(rows), 1)
        reasons = " ".join(e["reason"] for e in errors)
        self.assertIn("対応外ファイル", reasons)
        self.assertIn("読み込めません", reasons)

    def test_missing_columns_recorded_per_file(self):
        self.write_csv("bad.csv", "日付,店舗\n2026/12/01,渋谷\n")
        rows, errors = tool.collect_rows(self.config, self.input_dir)
        self.assertEqual(rows, [])
        self.assertIn("必要な列が見つかりません", errors[0]["reason"])

    def test_empty_input_dir_raises_input_error(self):
        with self.assertRaises(tool.InputError):
            tool.collect_rows(self.config, self.input_dir)

    def test_only_unsupported_files_raises_input_error(self):
        (self.input_dir / "data.xls").write_bytes(b"dummy")
        with self.assertRaises(tool.InputError):
            tool.collect_rows(self.config, self.input_dir)

    def test_missing_input_dir_is_created_and_raises(self):
        missing = self.input_dir / "not_here"
        with self.assertRaises(tool.InputError):
            tool.collect_rows(self.config, missing)
        self.assertTrue(missing.is_dir())


class TestEndToEndWithDummyData(unittest.TestCase):
    """同梱ダミーデータでの検算（数値が変わったらここで気づける）。"""

    def test_dummy_data_totals_and_workbook(self):
        config = tool.load_config()
        rows, errors = tool.collect_rows(config)  # 実際の input/ を使う
        self.assertEqual(len(rows), 47)
        self.assertEqual(len(errors), 3)
        self.assertEqual(sum(r["amount"] for r in rows), 862340)
        self.assertEqual(sum(r["quantity"] for r in rows), 592)
        self.assertEqual(min(r["date"] for r in rows), date(2026, 12, 1))
        self.assertEqual(max(r["date"] for r in rows), date(2026, 12, 30))

        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "report.xlsx"
            tool.build_workbook(rows, errors, output)
            wb = load_workbook(output)
            self.assertEqual(
                wb.sheetnames,
                ["サマリー", "商品別ランキング", "cleaned_data", "error_log"],
            )
            ws = wb["サマリー"]
            self.assertEqual(ws["B5"].value, 862340)  # 売上合計
            # 検算数式と検算結果（OK/NG）の数式が入っていること
            formulas = [
                str(c.value)
                for row in ws.iter_rows(min_col=1, max_col=2)
                for c in row
                if isinstance(c.value, str) and c.value.startswith("=")
            ]
            self.assertTrue(any("SUM(cleaned_data!" in f for f in formulas))
            self.assertTrue(any("OK（一致）" in f for f in formulas))


if __name__ == "__main__":
    unittest.main()
