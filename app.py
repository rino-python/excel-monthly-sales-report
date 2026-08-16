from __future__ import annotations

from pathlib import Path

import streamlit as st

import pandas as pd

from generate_sample import OUTPUT_NAME, SAMPLES_DIR, build_sample_dataframe
from src.excel_io import build_result_xlsx
from src.process import (
    InputFormatError,
    PRICE_ALIASES,
    QTY_ALIASES,
    issue_error_columns,
    process_sales_file,
)


def _is_missing(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def format_qty(value: object) -> str:
    if _is_missing(value):
        return ""
    try:
        return f"{int(round(float(value))):,}"
    except (TypeError, ValueError):
        return str(value)


def format_yen(value: object) -> str:
    if _is_missing(value):
        return ""
    try:
        return f"¥{int(round(float(value))):,}"
    except (TypeError, ValueError):
        return str(value)

ISSUE_CELL_CSS = "background-color: #F4C7C3"
JUDGMENT_ROW_CSS = {
    "要確認（売上減）": "background-color: #F4C7C3",
    "好調": "background-color: #D0E2F3",
    "新規": "background-color: #D9EAD3",
}
JUDGMENT_LABELS = ("要確認（売上減）", "好調", "新規", "横ばい")


def _present_alias(columns: pd.Index, aliases: tuple[str, ...]) -> str | None:
    for alias in aliases:
        if alias in columns:
            return alias
    return None


def style_issue_cells(row: pd.Series) -> list[str]:
    reason = str(row.get("理由", ""))
    styles = [""] * len(row)
    positions = {name: i for i, name in enumerate(row.index)}
    if "行番号" in positions:
        styles[positions["行番号"]] = "text-align: left; padding: 2px 4px;"
    for column in issue_error_columns(reason, list(row.index)):
        idx = positions[column]
        prefix = f"{styles[idx]}; " if styles[idx] else ""
        styles[idx] = f"{prefix}{ISSUE_CELL_CSS}"
    return styles


def style_judgment_rows(row: pd.Series) -> list[str]:
    fill = JUDGMENT_ROW_CSS.get(str(row.get("判定", "")), "")
    return [fill] * len(row)


def judgment_counts(summary: pd.DataFrame) -> dict[str, int]:
    if summary.empty or "判定" not in summary.columns:
        return {label: 0 for label in JUDGMENT_LABELS}
    counts = summary["判定"].value_counts()
    return {label: int(counts.get(label, 0)) for label in JUDGMENT_LABELS}


SAMPLE_PATH = SAMPLES_DIR / OUTPUT_NAME

st.set_page_config(
    page_title="月次売上 Excel 集計",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.html(
    """
<style>
[data-testid="stFileUploaderDropzoneInstructions"] > div > span,
[data-testid="stFileDropzoneInstructions"] > div > span {
  visibility: hidden;
}
[data-testid="stFileUploaderDropzoneInstructions"] > div > span::after,
[data-testid="stFileDropzoneInstructions"] > div > span::after {
  content: "ファイルをここにドラッグ＆ドロップ";
  visibility: visible;
  display: block;
}
[data-testid="stFileUploaderDropzoneInstructions"] > div > small,
[data-testid="stFileDropzoneInstructions"] > div > small {
  visibility: hidden;
}
[data-testid="stFileUploaderDropzoneInstructions"] > div > small::after,
[data-testid="stFileDropzoneInstructions"] > div > small::after {
  content: "1ファイルあたり上限 200MB ・ XLSX, CSV";
  visibility: visible;
  display: block;
}
[data-testid="stFileUploader"] [data-testid="stBaseButton-secondary"] {
  text-indent: -9999px;
  line-height: 0;
}
[data-testid="stFileUploader"] [data-testid="stBaseButton-secondary"]::after {
  content: "ファイルを選択";
  text-indent: 0;
  line-height: initial;
  display: inline-block;
}
.stAppDeployButton, [data-testid="stAppDeployButton"] {
  display: none !important;
}
[data-testid="stSidebar"] {
  border-right: 3px solid #1F4E79;
}
.sales-hero {
  background: linear-gradient(120deg, #1F4E79 0%, #2E6A9A 55%, #3D7AB0 100%);
  color: #F4F8FC;
  padding: 1.35rem 1.5rem 1.2rem;
  border-radius: 18px;
  margin-bottom: 0.4rem;
}
.sales-hero .kicker {
  display: inline-block;
  font-size: 0.72rem;
  letter-spacing: 0.08em;
  background: rgba(255,255,255,0.16);
  border: 1px solid rgba(255,255,255,0.28);
  padding: 0.18rem 0.55rem;
  border-radius: 999px;
  margin-bottom: 0.55rem;
}
.sales-hero h1 {
  font-size: 1.7rem;
  margin: 0 0 0.35rem 0;
  font-weight: 700;
}
.sales-hero p {
  margin: 0;
  opacity: 0.92;
  font-size: 0.95rem;
}
.scope-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 12px;
  margin: 0.6rem 0 0.9rem;
}
.scope-card {
  background: #F8FBFF;
  border: 1px solid #D5E0EC;
  border-radius: 14px;
  padding: 0.9rem 1rem;
}
.scope-card h3 {
  margin: 0 0 0.4rem 0;
  font-size: 0.92rem;
}
.scope-card ul {
  margin: 0;
  padding-left: 1.1rem;
  font-size: 0.88rem;
  line-height: 1.55;
}
.scope-card.out {
  background: #F7F3EC;
  border-color: #E4D9C8;
}
.legend {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  margin: 0.2rem 0 0.8rem;
}
.pill {
  font-size: 0.78rem;
  padding: 0.22rem 0.7rem;
  border-radius: 999px;
  border: 1px solid transparent;
}
.pill.drop { background: #F4C7C3; }
.pill.rise { background: #D0E2F3; }
.pill.fresh { background: #D9EAD3; }
.pill.flat { background: #E8EEF4; }
.idle-card {
  background: #F8FBFF;
  border: 1px dashed #1F4E79;
  border-radius: 16px;
  padding: 1.4rem 1.3rem;
  text-align: center;
}
.idle-card .label {
  color: #1F4E79;
  font-weight: 700;
  letter-spacing: 0.06em;
  font-size: 0.78rem;
  margin-bottom: 0.4rem;
}
.idle-card p {
  margin: 0;
  color: #3A4A58;
}
@media (max-width: 900px) {
  .scope-grid { grid-template-columns: 1fr; }
}
</style>
"""
)

if SAMPLE_PATH.exists():
    sample_bytes = SAMPLE_PATH.read_bytes()
else:
    from io import BytesIO

    buf = BytesIO()
    build_sample_dataframe().to_excel(buf, index=False, sheet_name="売上明細")
    sample_bytes = buf.getvalue()

with st.sidebar:
    st.markdown("### 集計パネル")
    st.caption("売上明細を1つ上げると、商品別の集計と要確認が出ます。")
    st.download_button(
        label="サンプルExcel",
        data=sample_bytes,
        file_name=OUTPUT_NAME,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    uploaded = st.file_uploader(
        "月次売上の Excel または CSV",
        type=["xlsx", "csv"],
        help="1行目に、使える列名を書いてください。並び順は不問です。品目など未対応の名前では読み取れません。",
    )
    st.caption("使える列：日付（売上日・取引日）／商品名（商品・品名）／数量と単価、または売上。カテゴリは任意。2シート目は読みません。")

st.html(
    """
<div class="sales-hero">
  <div class="kicker">DEMO · 月次売上</div>
  <h1>月次売上 Excel 集計</h1>
  <p>明細を1つ上げると、商品別の今月・前月・前月比と、直したほうがよい行を Excel で返します。元ファイルは書き換えません。</p>
</div>
<div class="scope-grid">
  <div class="scope-card">
    <h3>このデモで見られること</h3>
    <ul>
      <li>商品別の数量・売上と前月比</li>
      <li>売上減・好調・新規の判定</li>
      <li>空欄・日付エラー・マイナス数量などの要確認</li>
    </ul>
  </div>
  <div class="scope-card out">
    <h3>このデモの範囲外</h3>
    <ul>
      <li>Google アカウント連携や定期実行</li>
      <li>複数ブックの自動結合</li>
      <li>ログインが必要なクラウドからの取得</li>
    </ul>
  </div>
</div>
"""
)

if uploaded is None:
    st.html(
        """
<div class="idle-card">
  <div class="label">待機中</div>
  <p>左で売上ファイルを上げると、ここに集計が出ます。試しならサンプル Excel を使ってください。</p>
</div>
"""
    )
    st.stop()

try:
    result = process_sales_file(uploaded, filename=uploaded.name)
except InputFormatError as exc:
    st.error(str(exc))
    st.stop()
except Exception as exc:  # noqa: BLE001 — 画面に出して止める
    st.error(f"処理に失敗しました。ファイル形式を確認してください。（{exc}）")
    st.stop()

counts = judgment_counts(result.summary)
xlsx_bytes = build_result_xlsx(result)

with st.container(border=True):
    head_l, head_r = st.columns([3.2, 1.2])
    with head_l:
        st.markdown("#### 今回の集計結果")
        st.caption(
            f"対象月 {result.latest_month} ／ 比較月 {result.prev_month or 'なし'}。"
            "要確認行は集計に含めていません。"
        )
    with head_r:
        st.download_button(
            label="結果Excelを保存",
            data=xlsx_bytes,
            file_name="月次売上_集計結果.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("今月売上", f"¥{result.total_this_month:,.0f}")
    m2.metric("有効行", f"{result.valid_count} 件")
    m3.metric("要確認", f"{result.issue_count} 件")
    m4.metric("除外した売上", format_yen(result.excluded_sales) or "¥0")

    st.html(
        f"""
<div class="legend">
  <span class="pill drop">要確認（売上減） {counts['要確認（売上減）']}</span>
  <span class="pill rise">好調 {counts['好調']}</span>
  <span class="pill fresh">新規 {counts['新規']}</span>
  <span class="pill flat">横ばい {counts['横ばい']}</span>
</div>
"""
    )

    if result.issue_count:
        unknown = ""
        if result.excluded_amount_unknown:
            unknown = f"うち {result.excluded_amount_unknown} 行は金額を計算できませんでした。"
        st.warning(
            f"要確認 {result.issue_count} 行は集計に含めていません。"
            f"除外した売上（計算できた分）は {format_yen(result.excluded_sales) or '¥0'} です。"
            "前月比が実際とずれることがあるので、除外行数も確認してください。"
            f"{unknown}"
        )
    if result.prev_month is None:
        st.warning("比較できる前月データがありません。前月比は「—」になります。")

    tab_sum, tab_issues = st.tabs(["商品別集計", "要確認"])
    with tab_sum:
        view = result.summary.copy()
        for col in ("今月数量", "前月数量"):
            if col in view.columns:
                view[col] = view[col].map(format_qty)
        for col in ("今月売上", "前月売上"):
            if col in view.columns:
                view[col] = view[col].map(format_yen)
        if "前月比" in view.columns:
            view["前月比"] = view["前月比"].map(lambda x: f"{x:.1%}" if x is not None and x == x else "—")
        if "除外行数" in view.columns:
            view["除外行数"] = view["除外行数"].map(format_qty)
        st.dataframe(
            view.style.apply(style_judgment_rows, axis=1),
            use_container_width=True,
            hide_index=True,
            column_config={
                "判定": st.column_config.TextColumn("判定", width="medium"),
                "除外行数": st.column_config.TextColumn("除外行数", width="small"),
            },
        )
    with tab_issues:
        if result.issues.empty:
            st.success("要確認の行はありません。")
        else:
            issues_view = result.issues.copy()
            issues_view["行番号"] = issues_view["行番号"].map(
                lambda v: "" if _is_missing(v) else str(int(v))
            )
            qty_col = _present_alias(issues_view.columns, QTY_ALIASES)
            if qty_col:
                issues_view[qty_col] = issues_view[qty_col].map(format_qty)
            price_col = _present_alias(issues_view.columns, PRICE_ALIASES)
            if price_col:
                issues_view[price_col] = issues_view[price_col].map(format_yen)
            st.dataframe(
                issues_view.style.apply(style_issue_cells, axis=1),
                use_container_width=True,
                hide_index=True,
                column_config={
                    "行番号": st.column_config.TextColumn("行番号", width="small"),
                },
            )

