from __future__ import annotations

import unittest
from io import BytesIO

import pandas as pd

from src.process import InputFormatError, issue_error_columns, process_sales_file


def process_xlsx(df: pd.DataFrame, filename: str = "t.xlsx"):
    buf = BytesIO()
    df.to_excel(buf, index=False)
    buf.seek(0)
    return process_sales_file(buf, filename=filename)


class ProcessSalesFileTests(unittest.TestCase):
    def test_alias_columns(self) -> None:
        df = pd.DataFrame(
            [
                {"売上日": "2026-06-01", "品名": "A", "個数": 2, "価格": 100},
                {"売上日": "2026-07-01", "品名": "A", "個数": 3, "価格": 100},
            ]
        )
        result = process_xlsx(df)
        self.assertEqual(result.latest_month, "2026-07")
        self.assertEqual(result.prev_month, "2026-06")
        self.assertEqual(result.total_this_month, 300)
        row = result.summary.iloc[0]
        self.assertEqual(row["商品名"], "A")
        self.assertEqual(row["判定"], "好調")

    def test_amount_column_only(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-06-01", "商品名": "A", "売上": 1000},
                {"日付": "2026-07-01", "商品名": "A", "売上": 1000},
            ]
        )
        result = process_xlsx(df)
        self.assertEqual(result.total_this_month, 1000)
        self.assertEqual(result.summary.iloc[0]["判定"], "横ばい")
        self.assertEqual(result.issue_count, 0)

    def test_csv_cp932(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-06-01", "商品名": "パン", "数量": 1, "単価": 200},
                {"日付": "2026-07-01", "商品名": "パン", "数量": 1, "単価": 200},
            ]
        )
        raw = df.to_csv(index=False).encode("cp932")
        result = process_sales_file(BytesIO(raw), filename="売上.csv")
        self.assertEqual(result.total_this_month, 200)
        self.assertEqual(result.summary.iloc[0]["商品名"], "パン")

    def test_no_previous_month(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-07-01", "商品名": "A", "数量": 2, "単価": 100},
            ]
        )
        result = process_xlsx(df)
        self.assertIsNone(result.prev_month)
        self.assertEqual(result.summary.iloc[0]["判定"], "新規")

    def test_incomparable_when_both_months_zero(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-06-01", "商品名": "A", "数量": 0, "単価": 100},
                {"日付": "2026-07-01", "商品名": "A", "数量": 0, "単価": 100},
            ]
        )
        result = process_xlsx(df)
        self.assertEqual(result.summary.iloc[0]["判定"], "比較不可")

    def test_negative_qty_flagged_even_with_amount_column(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-07-01", "商品名": "A", "数量": 2, "単価": 100, "売上": 200},
                {"日付": "2026-07-02", "商品名": "A", "数量": -1, "単価": 100, "売上": 5000},
            ]
        )
        result = process_xlsx(df)
        self.assertEqual(result.issue_count, 1)
        self.assertIn("数量がマイナスです", str(result.issues.iloc[0]["理由"]))
        self.assertEqual(result.total_this_month, 200)
        self.assertEqual(result.summary.iloc[0]["除外行数"], 1)

    def test_amount_mismatch_goes_to_issues(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-07-01", "商品名": "A", "数量": 2, "単価": 100, "売上": 200},
                {"日付": "2026-07-02", "商品名": "A", "数量": 2, "単価": 100, "売上": 999},
            ]
        )
        result = process_xlsx(df)
        self.assertEqual(result.issue_count, 1)
        self.assertIn("売上と数量×単価が一致しません", str(result.issues.iloc[0]["理由"]))
        cols = issue_error_columns(str(result.issues.iloc[0]["理由"]), list(result.issues.columns))
        self.assertEqual(set(cols), {"数量", "単価", "売上"})

    def test_excluded_rows_visible_on_summary_and_totals(self) -> None:
        df = pd.DataFrame(
            [
                {"日付": "2026-06-01", "商品名": "チーズケーキ", "数量": 10, "単価": 100},
                {"日付": "2026-06-02", "商品名": "チーズケーキ", "数量": 10, "単価": 100},
                {"日付": "不明", "商品名": "チーズケーキ", "数量": 10, "単価": 100},
                {"日付": "2026-07-01", "商品名": "チーズケーキ", "数量": 20, "単価": 100},
            ]
        )
        result = process_xlsx(df)
        row = result.summary.iloc[0]
        self.assertEqual(row["前月売上"], 2000)
        self.assertEqual(row["今月売上"], 2000)
        self.assertEqual(row["判定"], "横ばい")
        self.assertEqual(row["除外行数"], 1)
        self.assertEqual(result.excluded_sales, 1000)
        self.assertEqual(result.valid_count, 3)
        self.assertEqual(result.excluded_amount_unknown, 0)

    def test_negative_sales_highlights_amount_column(self) -> None:
        cols = issue_error_columns("売上がマイナスです", ["日付", "商品名", "売上"])
        self.assertEqual(cols, ["売上"])

    def test_missing_required_columns(self) -> None:
        with self.assertRaises(InputFormatError):
            process_sales_file(BytesIO(b"a,b\n1,2"), filename="bad.csv")


if __name__ == "__main__":
    unittest.main()
