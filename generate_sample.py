from __future__ import annotations

from pathlib import Path

import pandas as pd

SAMPLES_DIR = Path(__file__).resolve().parent / "samples"
OUTPUT_NAME = "月次売上_サンプル.xlsx"


def build_sample_dataframe() -> pd.DataFrame:
    """架空の北窓ベーカリー。6〜7月の売上。好調・売上減・新規と、壊した行を混ぜる。"""
    rows: list[dict[str, object]] = []

    june = [
        ("食パン", "パン", 120, 220),
        ("クロワッサン", "パン", 80, 280),
        ("チーズケーキ", "スイーツ", 40, 480),
        ("シナモンロール", "パン", 20, 350),
        ("ブレンドコーヒー", "ドリンク", 200, 350),
        ("カフェラテ", "ドリンク", 150, 420),
    ]
    july = [
        ("食パン", "パン", 110, 220),
        ("クロワッサン", "パン", 95, 280),
        ("チーズケーキ", "スイーツ", 28, 480),  # 大きく減少 → 要確認（売上減）
        ("シナモンロール", "パン", 32, 350),  # +60% → 好調
        ("ブレンドコーヒー", "ドリンク", 210, 350),
        ("カフェラテ", "ドリンク", 160, 420),
        ("レモンケーキ", "スイーツ", 25, 500),  # 新規
    ]

    for day, catalog in ((6, june), (7, july)):
        for i, (name, category, qty, price) in enumerate(catalog, start=1):
            rows.append(
                {
                    "日付": f"2026-{day:02d}-{i:02d}",
                    "商品名": name,
                    "カテゴリ": category,
                    "数量": qty,
                    "単価": price,
                }
            )

    # 要確認デモ用（集計からは除外される）
    rows.extend(
        [
            {"日付": "2026-07-20", "商品名": "", "カテゴリ": "パン", "数量": 3, "単価": 220},
            {"日付": "不明", "商品名": "クロワッサン", "カテゴリ": "パン", "数量": 2, "単価": 280},
            {"日付": "2026-07-22", "商品名": "食パン", "カテゴリ": "パン", "数量": -1, "単価": 220},
        ]
    )
    return pd.DataFrame(rows)


def main() -> Path:
    SAMPLES_DIR.mkdir(exist_ok=True)
    path = SAMPLES_DIR / OUTPUT_NAME
    df = build_sample_dataframe()
    df.to_excel(path, index=False, sheet_name="売上明細")
    print(f"wrote {path}")
    return path


if __name__ == "__main__":
    main()
