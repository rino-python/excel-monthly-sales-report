from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

from src.excel_io import build_result_xlsx
from src.process import InputFormatError, process_sales_file


def main() -> None:
    path = Path("samples/月次売上_サンプル.xlsx")
    result = process_sales_file(path, filename=path.name)
    print("month", result.latest_month, "prev", result.prev_month)
    print("total", round(result.total_this_month), "issues", result.issue_count, "drops", result.drop_count)
    print(result.summary[["商品名", "判定", "今月売上", "前月売上"]].to_string(index=False))
    print(result.issues.to_string(index=False))
    assert list(result.issues.columns) == ["行番号", "日付", "商品名", "カテゴリ", "数量", "単価", "理由"]
    assert "除外行数" in result.summary.columns
    assert result.valid_count == 13
    assert result.issue_count == 3
    assert result.drop_count == 1
    assert result.excluded_sales == 1000
    bread_excl = result.summary.loc[result.summary["商品名"] == "食パン", "除外行数"]
    assert (bread_excl == 1).all()
    roll_excl = result.summary.loc[result.summary["商品名"] == "クロワッサン", "除外行数"]
    assert (roll_excl == 1).all()
    assert "レモンケーキ" in set(result.summary["商品名"])
    cheese = result.summary.loc[result.summary["商品名"] == "チーズケーキ", "判定"]
    assert (cheese == "要確認（売上減）").all()
    roll = result.summary.loc[result.summary["商品名"] == "シナモンロール", "判定"]
    assert (roll == "好調").all()
    xlsx = build_result_xlsx(result)
    assert len(xlsx) > 1000
    wb = load_workbook(BytesIO(xlsx))
    assert wb["判定基準"]["A1"].value == "判定の基準"
    assert wb.sheetnames == ["商品別集計", "要確認", "判定基準", "処理メモ"]
    meta = wb["処理メモ"]
    labels = [row[0].value for row in meta.iter_rows(min_row=2, max_col=1)]
    assert "有効行数" in labels
    assert "除外した売上" in labels
    issues_ws = wb["要確認"]

    def is_error_red(cell) -> bool:
        rgb = getattr(cell.fill.fgColor, "rgb", None)
        return rgb in ("F4C7C3", "00F4C7C3")

    assert is_error_red(issues_ws["C2"])  # 商品名が空
    assert is_error_red(issues_ws["B3"])  # 日付が不明
    assert is_error_red(issues_ws["E4"])  # 数量がマイナス
    assert not is_error_red(issues_ws["D2"])
    Path("samples/月次売上_集計結果_確認用.xlsx").write_bytes(xlsx)
    print("ok", len(xlsx), "bytes")
    try:
        process_sales_file(BytesIO(b"a,b\n1,2"), filename="bad.csv")
        raise SystemExit("should have failed")
    except InputFormatError as exc:
        print("format_error_ok", str(exc)[:60])


if __name__ == "__main__":
    main()
