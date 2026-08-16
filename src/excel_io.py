"""集計結果を、人が開いてすぐ使える Excel バイト列にする。元ファイルは触らない。"""

from __future__ import annotations

import unicodedata
from io import BytesIO

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.workbook import Workbook

from src.process import ProcessResult, issue_error_columns, judgment_criteria_rows

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
DROP_FILL = PatternFill("solid", fgColor="F4C7C3")
NEW_FILL = PatternFill("solid", fgColor="D9EAD3")
RISE_FILL = PatternFill("solid", fgColor="D0E2F3")
THIN = Border(
    left=Side(style="thin", color="D0D0D0"),
    right=Side(style="thin", color="D0D0D0"),
    top=Side(style="thin", color="D0D0D0"),
    bottom=Side(style="thin", color="D0D0D0"),
)


def _style_header(ws, max_col: int | None = None, max_row: int | None = None) -> None:
    last_col = max_col or ws.max_column
    last_row = max_row or ws.max_row
    for col in range(1, last_col + 1):
        cell = ws.cell(1, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(last_col)}{last_row}"


def _display_width(text: str) -> float:
    width = 0.0
    for char in text:
        width += 2.0 if unicodedata.east_asian_width(char) in {"W", "F"} else 1.0
    return width


def _cell_display_text(cell) -> str:
    value = cell.value
    if value is None:
        return ""
    fmt = cell.number_format or "General"
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        if "¥" in fmt or "￥" in fmt:
            return f"¥{int(round(value)):,}"
        if "%" in fmt:
            return f"{value:.1%}"
        if "#,##0" in fmt:
            return f"{int(round(value)):,}"
    return str(value)


def _autosize(ws, min_width: float = 8, max_width: float = 28, header_extra: float = 3.0) -> None:
    """日本語と表示形式（¥、%）を見て、文字が収まる列幅にする。"""
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        longest = 0.0
        for index, cell in enumerate(col):
            width = _display_width(_cell_display_text(cell))
            if index == 0:
                width += header_extra
            longest = max(longest, width)
        ws.column_dimensions[letter].width = min(max_width, max(min_width, longest + 1.2))


def _write_df(ws, df) -> None:
    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(list(row))


def _write_criteria_sheet(ws) -> None:
    """判定の基準を独立したシートに書く。"""
    title_font = Font(bold=True, size=14, color="1F4E79")
    body_font = Font(size=11)
    header_font = Font(bold=True, color="FFFFFF")
    wrap = Alignment(wrap_text=True, vertical="center")

    title_cell = ws.cell(1, 1, "判定の基準")
    title_cell.font = title_font
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

    formula = ws.cell(2, 1, "前月比 ＝（今月売上 − 前月売上）÷ 前月売上")
    formula.font = body_font
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)

    header_row = 4
    h_name = ws.cell(header_row, 1, "判定")
    h_rule = ws.cell(header_row, 2, "基準")
    for cell in (h_name, h_rule):
        cell.fill = HEADER_FILL
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN

    fills = {
        "要確認（売上減）": DROP_FILL,
        "好調": RISE_FILL,
        "新規": NEW_FILL,
    }
    for offset, (name, rule) in enumerate(judgment_criteria_rows(), start=1):
        row = header_row + offset
        name_cell = ws.cell(row, 1, name)
        rule_cell = ws.cell(row, 2, rule)
        name_cell.font = body_font
        rule_cell.font = body_font
        rule_cell.alignment = wrap
        fill = fills.get(name)
        for cell in (name_cell, rule_cell):
            cell.border = THIN
            if fill is not None:
                cell.fill = fill

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 48
    ws.row_dimensions[1].height = 22
    for row in range(header_row + 1, header_row + 1 + len(judgment_criteria_rows())):
        ws.row_dimensions[row].height = 22


def build_result_xlsx(result: ProcessResult) -> bytes:
    wb = Workbook()

    ws_sum = wb.active
    ws_sum.title = "商品別集計"
    summary = result.summary.copy()
    # Excel ではパーセント表示するため、欠損は空欄のままにする
    _write_df(ws_sum, summary)
    data_cols = summary.shape[1]
    data_rows = summary.shape[0] + 1
    _style_header(ws_sum, max_col=data_cols, max_row=data_rows)

    header = [cell.value for cell in ws_sum[1]]
    ratio_idx = header.index("前月比") + 1 if "前月比" in header else None
    label_idx = header.index("判定") + 1 if "判定" in header else None
    yen_names = {"今月売上", "前月売上"}
    qty_names = {"今月数量", "前月数量", "除外行数"}

    for row in ws_sum.iter_rows(min_row=2, max_row=ws_sum.max_row):
        label = row[label_idx - 1].value if label_idx else None
        fill = None
        if label == "要確認（売上減）":
            fill = DROP_FILL
        elif label == "好調":
            fill = RISE_FILL
        elif label == "新規":
            fill = NEW_FILL
        for cell in row:
            cell.border = THIN
            if fill is not None:
                cell.fill = fill
            name = ws_sum.cell(1, cell.column).value
            if name in yen_names:
                cell.number_format = '¥#,##0'
            elif name in qty_names:
                cell.number_format = "#,##0"
        if ratio_idx:
            ratio_cell = row[ratio_idx - 1]
            if ratio_cell.value is None or pd.isna(ratio_cell.value):
                ratio_cell.value = "—"
                ratio_cell.alignment = Alignment(horizontal="center")
            else:
                ratio_cell.number_format = "0.0%"

    _autosize(ws_sum)

    ws_issues = wb.create_sheet("要確認")
    _write_df(ws_issues, result.issues)
    _style_header(ws_issues)
    headers = [cell.value for cell in ws_issues[1]]
    header_names = [str(h) if h is not None else "" for h in headers]
    reason_idx = header_names.index("理由") if "理由" in header_names else None
    for row in ws_issues.iter_rows(min_row=2, max_row=ws_issues.max_row):
        reason = ""
        if reason_idx is not None:
            reason = str(row[reason_idx].value or "")
        error_cols = set(issue_error_columns(reason, header_names))
        for cell in row:
            cell.border = THIN
            col_name = header_names[cell.column - 1]
            if col_name in error_cols:
                cell.fill = DROP_FILL
    if ws_issues.max_row == 1:
        ws_issues.append(["（要確認の行はありません）"] + [""] * max(ws_issues.max_column - 1, 0))
    _autosize(ws_issues)


    ws_rule = wb.create_sheet("判定基準")
    _write_criteria_sheet(ws_rule)

    ws_meta = wb.create_sheet("処理メモ")
    rows = [
        ("項目", "内容"),
        ("元ファイル", result.source_name),
        ("集計対象月", result.latest_month),
        ("比較月", result.prev_month or "データなし（比較不可）"),
        ("今月売上合計", result.total_this_month),
        ("有効行数", result.valid_count),
        ("要確認行数", result.issue_count),
        ("除外した売上", result.excluded_sales),
        ("金額不明の要確認行", result.excluded_amount_unknown),
        ("売上減の商品数", result.drop_count),
    ]
    for row in rows:
        ws_meta.append(list(row))
    _style_header(ws_meta)
    yen_items = {"今月売上合計", "除外した売上"}
    right = Alignment(horizontal="right", vertical="center")
    for row in ws_meta.iter_rows(min_row=2, min_col=1, max_col=2, max_row=ws_meta.max_row):
        label, value_cell = row[0], row[1]
        value_cell.alignment = right
        if label.value in yen_items:
            value_cell.number_format = "¥#,##0"
    _autosize(ws_meta)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
