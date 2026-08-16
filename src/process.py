"""月次売上Excel/CSVを集計し、要確認行を洗い出す。元ファイルは書き換えない。"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import BinaryIO

import pandas as pd

DROP_THRESHOLD = -0.20  # 前月比がこれ以下なら「要確認（売上減）」
RISE_THRESHOLD = 0.20
AMOUNT_MISMATCH_YEN = 1.0  # 売上と数量×単価の差がこれ以上なら要確認


def judgment_criteria_rows() -> list[tuple[str, str]]:
    drop_pct = abs(int(round(DROP_THRESHOLD * 100)))
    rise_pct = int(round(RISE_THRESHOLD * 100))
    return [
        ("要確認（売上減）", f"前月比が -{drop_pct}% 以下（売上が {drop_pct}% 以上減った）"),
        ("好調", f"前月比が +{rise_pct}% 以上"),
        ("横ばい", f"-{drop_pct}% より大きく、+{rise_pct}% より小さい"),
        ("新規", "前月の売上がなく、今月の売上がある"),
        ("今月実績なし", "前月の売上があり、今月の売上がない"),
        ("比較不可", "前月比を計算できない（前月売上が 0 など）"),
    ]


def judgment_criteria_markdown() -> str:
    lines = [
        "判定は **売上の前月比** です。",
        "",
        "前月比 ＝（今月売上 − 前月売上）÷ 前月売上",
        "",
        "| 判定 | 基準 |",
        "|---|---|",
    ]
    for name, rule in judgment_criteria_rows():
        lines.append(f"| {name} | {rule} |")
    return "\n".join(lines)


DATE_ALIASES = ("日付", "売上日", "取引日")
PRODUCT_ALIASES = ("商品名", "商品", "品名")
QTY_ALIASES = ("数量", "個数", "販売数")
PRICE_ALIASES = ("単価", "価格")
AMOUNT_ALIASES = ("売上", "金額", "売上金額")
CATEGORY_ALIASES = ("カテゴリ", "分類", "部門")


def _add_alias_hit(hits: list[str], columns: list[str], aliases: tuple[str, ...]) -> None:
    for alias in aliases:
        if alias in columns and alias not in hits:
            hits.append(alias)
            return


def issue_error_columns(reason: str, columns: list[str]) -> list[str]:
    """要確認の理由から、色を付ける列名を返す。"""
    hits: list[str] = []
    mismatch = "売上と数量×単価" in reason
    if "商品名が空" in reason:
        _add_alias_hit(hits, columns, PRODUCT_ALIASES)
    if "日付を解釈できません" in reason:
        _add_alias_hit(hits, columns, DATE_ALIASES)
    if "数量が" in reason or mismatch:
        _add_alias_hit(hits, columns, QTY_ALIASES)
    if "単価が" in reason or mismatch:
        _add_alias_hit(hits, columns, PRICE_ALIASES)
    if "売上がマイナス" in reason or "売上を計算できません" in reason or mismatch:
        _add_alias_hit(hits, columns, AMOUNT_ALIASES)
    return hits


class InputFormatError(ValueError):
    """列不足など、ユーザーが直せる入力エラー。"""


@dataclass
class ProcessResult:
    summary: pd.DataFrame
    issues: pd.DataFrame
    valid_rows: pd.DataFrame
    latest_month: str
    prev_month: str | None
    total_this_month: float
    valid_count: int
    issue_count: int
    drop_count: int
    excluded_sales: float
    excluded_amount_unknown: int
    source_name: str


def _pick_column(columns: list[str], aliases: tuple[str, ...]) -> str | None:
    normalized = {str(c).strip(): str(c) for c in columns}
    for alias in aliases:
        if alias in normalized:
            return normalized[alias]
    return None


def _read_table(source: BytesIO | BinaryIO | Path, filename: str) -> pd.DataFrame:
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv":
        raw = source.read() if not isinstance(source, Path) else Path(source).read_bytes()
        for encoding in ("utf-8-sig", "cp932", "utf-8"):
            try:
                return pd.read_csv(BytesIO(raw), encoding=encoding)
            except UnicodeDecodeError:
                continue
        raise InputFormatError("CSVの文字コードを読み取れませんでした。UTF-8 か Shift-JIS で保存してください。")
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(source, engine="openpyxl")
    raise InputFormatError("対応形式は .xlsx と .csv です。")


def _to_number(value: object) -> float | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, str) and value.strip() == "":
        return None
    if isinstance(value, str):
        value = value.replace(",", "").replace("¥", "").replace("円", "").strip()
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    if pd.isna(number):
        return None
    return number


def process_sales_file(
    source: BytesIO | BinaryIO | Path,
    filename: str = "upload.xlsx",
) -> ProcessResult:
    df = _read_table(source, filename)
    if df.empty:
        raise InputFormatError("ファイルにデータ行がありません。")

    df.columns = [str(c).strip() for c in df.columns]
    date_col = _pick_column(list(df.columns), DATE_ALIASES)
    product_col = _pick_column(list(df.columns), PRODUCT_ALIASES)
    qty_col = _pick_column(list(df.columns), QTY_ALIASES)
    price_col = _pick_column(list(df.columns), PRICE_ALIASES)
    amount_col = _pick_column(list(df.columns), AMOUNT_ALIASES)
    category_col = _pick_column(list(df.columns), CATEGORY_ALIASES)

    missing: list[str] = []
    if date_col is None:
        missing.append("日付（または 売上日 / 取引日）")
    if product_col is None:
        missing.append("商品名（または 商品 / 品名）")
    if amount_col is None and (qty_col is None or price_col is None):
        missing.append("売上（または 数量と単価）")
    if missing:
        raise InputFormatError(
            "必要な列が見つかりません: " + "、".join(missing) + "。1行目をヘッダーにしてください。"
        )

    issues_rows: list[dict[str, object]] = []
    valid_rows: list[dict[str, object]] = []
    excluded_keys: list[tuple[str, ...]] = []
    excluded_sales = 0.0
    excluded_amount_unknown = 0

    for excel_row, record in enumerate(df.to_dict(orient="records"), start=2):
        reasons: list[str] = []

        product = record.get(product_col)
        product_text = "" if product is None or (isinstance(product, float) and pd.isna(product)) else str(product).strip()
        if not product_text:
            reasons.append("商品名が空です")

        parsed_date = pd.to_datetime(record.get(date_col), errors="coerce")
        if pd.isna(parsed_date):
            reasons.append("日付を解釈できません")

        qty = _to_number(record.get(qty_col)) if qty_col else None
        price = _to_number(record.get(price_col)) if price_col else None
        raw_amount = _to_number(record.get(amount_col)) if amount_col else None
        amount = raw_amount

        if qty is not None and qty < 0:
            reasons.append("数量がマイナスです")
        elif qty_col and qty is None and amount is None:
            reasons.append("数量が数値ではありません")

        if price is not None and price < 0:
            reasons.append("単価がマイナスです")
        elif price_col and price is None and amount is None:
            reasons.append("単価が数値ではありません")

        if amount is None:
            if qty is not None and price is not None and qty >= 0 and price >= 0:
                amount = qty * price
            elif not qty_col or not price_col:
                reasons.append("売上を計算できません")

        if amount is not None and amount < 0:
            reasons.append("売上がマイナスです")

        if (
            raw_amount is not None
            and qty is not None
            and price is not None
            and abs(qty * price - raw_amount) >= AMOUNT_MISMATCH_YEN
        ):
            reasons.append("売上と数量×単価が一致しません")

        category = ""
        if category_col:
            raw_cat = record.get(category_col)
            if raw_cat is not None and not (isinstance(raw_cat, float) and pd.isna(raw_cat)):
                category = str(raw_cat).strip()

        if reasons:
            tracked = raw_amount
            if tracked is None and qty is not None and price is not None:
                tracked = qty * price
            if tracked is not None:
                excluded_sales += float(tracked)
            else:
                excluded_amount_unknown += 1
            if product_text:
                if category_col:
                    excluded_keys.append((product_text, category))
                else:
                    excluded_keys.append((product_text,))
            issue_record: dict[str, object] = {"行番号": excel_row}
            for col in df.columns:
                if col in ("行番号", "理由"):
                    continue
                issue_record[col] = record.get(col)
            issue_record["理由"] = " / ".join(reasons)
            issues_rows.append(issue_record)
            continue

        valid_rows.append(
            {
                "日付": parsed_date,
                "年月": parsed_date.to_period("M"),
                "商品名": product_text,
                "カテゴリ": category,
                "数量": qty if qty is not None else 0.0,
                "単価": price if price is not None else None,
                "売上": float(amount) if amount is not None else 0.0,
            }
        )

    issue_cols = ["行番号", *[c for c in df.columns if c not in ("行番号", "理由")], "理由"]
    issues = pd.DataFrame(issues_rows, columns=issue_cols) if issues_rows else pd.DataFrame(columns=issue_cols)
    valid = pd.DataFrame(valid_rows)
    if valid.empty:
        raise InputFormatError("有効なデータ行が1件もありません。要確認の内容を直して再アップロードしてください。")

    latest = valid["年月"].max()
    prev = latest - 1
    has_prev = bool((valid["年月"] == prev).any())

    this_month = valid[valid["年月"] == latest]
    prev_month_df = valid[valid["年月"] == prev] if has_prev else valid.iloc[0:0]

    group_cols = ["商品名"]
    if category_col:
        group_cols = ["商品名", "カテゴリ"]

    now = this_month.groupby(group_cols, dropna=False).agg(今月数量=("数量", "sum"), 今月売上=("売上", "sum")).reset_index()
    before = prev_month_df.groupby(group_cols, dropna=False).agg(前月数量=("数量", "sum"), 前月売上=("売上", "sum")).reset_index()
    summary = now.merge(before, on=group_cols, how="outer")
    summary[["今月数量", "今月売上", "前月数量", "前月売上"]] = summary[
        ["今月数量", "今月売上", "前月数量", "前月売上"]
    ].fillna(0)

    def _ratio(row: pd.Series) -> float | None:
        if row["前月売上"] == 0:
            return None
        return (row["今月売上"] - row["前月売上"]) / row["前月売上"]

    def _label(row: pd.Series) -> str:
        if row["前月売上"] == 0 and row["今月売上"] > 0:
            return "新規"
        if row["今月売上"] == 0 and row["前月売上"] > 0:
            return "今月実績なし"
        ratio = _ratio(row)
        if ratio is None:
            return "比較不可"
        if ratio <= DROP_THRESHOLD:
            return "要確認（売上減）"
        if ratio >= RISE_THRESHOLD:
            return "好調"
        return "横ばい"

    summary["前月比"] = summary.apply(_ratio, axis=1)
    summary["判定"] = summary.apply(_label, axis=1)
    excluded_counts = Counter(excluded_keys)

    def _excluded_count(row: pd.Series) -> int:
        key = (row["商品名"], row["カテゴリ"]) if category_col else (row["商品名"],)
        return int(excluded_counts.get(key, 0))

    summary["除外行数"] = summary.apply(_excluded_count, axis=1)
    summary = summary.sort_values(["今月売上", "商品名"], ascending=[False, True]).reset_index(drop=True)

    return ProcessResult(
        summary=summary,
        issues=issues,
        valid_rows=valid,
        latest_month=str(latest),
        prev_month=str(prev) if has_prev else None,
        total_this_month=float(this_month["売上"].sum()),
        valid_count=int(len(valid)),
        issue_count=int(len(issues)),
        drop_count=int((summary["判定"] == "要確認（売上減）").sum()),
        excluded_sales=float(excluded_sales),
        excluded_amount_unknown=int(excluded_amount_unknown),
        source_name=filename,
    )
