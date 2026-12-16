"""デモ用の架空売上データを作成する（乱数の種を固定しているため、何度実行しても同じ内容になる）。

    python scripts/generate_sample_data.py

出力先：sample_data/v2/
- 渋谷店_売上_2025-2026.csv      UTF-8（BOM付き）、標準の列名
- 横浜店_売上_2025-2026.csv      Shift_JIS、標準の列名（Windows版Excelの「CSV（コンマ区切り）」を想定）
- オンライン売上_2025-2026.xlsx  Excel、社内独自の列名（売上日・品名・販売数・販売単価…）＋ 表紙シート
- エラー確認用_不正データ.csv     検証機能の確認用（不正な日付・数量・空欄・重複など）

店舗名・商品名・数値はすべて架空です。実在の企業・店舗・取引とは関係ありません。
"""

from __future__ import annotations

import csv
import io
import random
from datetime import date, timedelta
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

OUT = Path(__file__).resolve().parent.parent / "sample_data" / "v2"
START, END = date(2025, 1, 1), date(2026, 11, 30)

# （商品名, カテゴリ, 単価）すべて架空の商品
PRODUCTS = [
    ("ブレンドコーヒー豆 200g", "コーヒー豆", 1280),
    ("深煎りコーヒー豆 200g", "コーヒー豆", 1380),
    ("カフェインレス豆 200g", "コーヒー豆", 1480),
    ("ドリップバッグ 10袋", "ドリップバッグ", 980),
    ("ドリップバッグ 30袋", "ドリップバッグ", 2600),
    ("カフェラテベース 500ml", "飲料", 1100),
    ("焼き菓子アソート", "焼き菓子", 1500),
    ("季節限定クッキー", "焼き菓子", 800),
    ("オリジナルマグカップ", "雑貨", 2200),
    ("ギフトセット", "ギフト", 3800),
]
# 月ごとの季節変動（12月は贈答需要で高く、8月は低い想定）
SEASON = {1: 0.95, 2: 0.85, 3: 0.95, 4: 1.0, 5: 1.05, 6: 0.95, 7: 0.9, 8: 0.8, 9: 0.95, 10: 1.05, 11: 1.15, 12: 1.45}
STORES = {
    # 店舗名: (1日の平均注文数, 年間の伸び率, 注文IDの接頭辞)
    "渋谷店": (5.0, 0.03, "SBY"),
    "横浜店": (3.5, -0.04, "YKH"),
    "オンラインストア": (3.0, 0.30, "WEB"),
}


def generate_store(rng: random.Random, store: str) -> list[list]:
    base, growth, prefix = STORES[store]
    rows: list[list] = []
    order_no = 0
    day = START
    while day <= END:
        years = (day - START).days / 365
        expected = base * SEASON[day.month] * (1 + growth) ** years * (1.15 if day.weekday() >= 5 else 1.0)
        orders = max(0, round(rng.gauss(expected, expected ** 0.5)))
        for _ in range(orders):
            order_no += 1
            order_id = f"{prefix}-{day:%y%m}-{order_no:05d}"
            weights = [3, 2, 1, 3, 1, 2, 2, 2 if day.month in (10, 11, 12) else 1, 1, 4 if day.month == 12 else 1]
            lines = rng.choice([1, 1, 1, 2, 2, 3])
            picked: list[tuple[str, str, int]] = []
            while len(picked) < lines:  # 1つの注文の中では同じ商品を重複させない
                item = rng.choices(PRODUCTS, weights=weights)[0]
                if item not in picked:
                    picked.append(item)
            for name, category, price in picked:
                qty = rng.choices([1, 2, 3, 4], weights=[6, 3, 1, 0.5])[0]
                rows.append([day.isoformat(), name, qty, price, store, order_id, category])
        day += timedelta(days=1)
    return rows


def write_csv(path: Path, header: list[str], rows: list[list], encoding: str) -> None:
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow(header)
    writer.writerows(rows)
    path.write_bytes(buf.getvalue().encode(encoding))


def write_online_xlsx(path: Path, rows: list[list]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上明細"
    ws.append(["売上日", "品名", "販売数", "販売単価", "店舗名", "伝票番号", "分類"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for d, name, qty, price, store, oid, cat in rows:
        ws.append([date.fromisoformat(d), name, qty, price, store, oid, cat])
        ws.cell(row=ws.max_row, column=1).number_format = "yyyy/mm/dd"
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["F"].width = 18
    notes = wb.create_sheet("メモ")
    notes.append(["このファイルは架空のデモデータです。"])
    notes.append(["列名が標準と異なるため、アプリの「列名マッピング」で対応付けを確認できます。"])
    wb.save(path)


ERROR_ROWS = [
    ["2026-11-01", "ブレンドコーヒー豆 200g", "2", "1280", "渋谷店", "ERR-0001", "コーヒー豆"],
    ["2026/11/02", "ドリップバッグ 10袋", "3", "980", "渋谷店", "ERR-0002", "ドリップバッグ"],  # 正常（スラッシュ区切りは可）
    ["2026-11-31", "焼き菓子アソート", "1", "1500", "渋谷店", "ERR-0003", "焼き菓子"],  # 存在しない日付
    ["2026-11-04", "", "1", "800", "渋谷店", "ERR-0004", "焼き菓子"],  # 商品名が空欄
    ["2026-11-05", "オリジナルマグカップ", "-1", "2200", "渋谷店", "ERR-0005", "雑貨"],  # 数量が負数
    ["2026-11-06", "ギフトセット", "1", "3,800円", "渋谷店", "ERR-0006", "ギフト"],  # 単価に単位
    ["2026-11-07", "カフェラテベース 500ml", "1.5", "1100", "渋谷店", "ERR-0007", "飲料"],  # 数量が小数
    ["", "深煎りコーヒー豆 200g", "1", "1380", "渋谷店", "ERR-0008", "コーヒー豆"],  # 日付が空欄
    ["2026-11-01", "ブレンドコーヒー豆 200g", "2", "1280", "渋谷店", "ERR-0001", "コーヒー豆"],  # 1行目と重複（警告）
    ["2026-11-09", "=HYPERLINK(\"http://example.com\",\"クリック\")", "1", "100", "渋谷店", "ERR-0009", "雑貨"],  # 数式（警告）
]


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    rng = random.Random(20261216)
    header = ["日付", "商品名", "数量", "単価", "店舗", "注文ID", "カテゴリ"]
    write_csv(OUT / "渋谷店_売上_2025-2026.csv", header, generate_store(rng, "渋谷店"), "utf-8-sig")
    write_csv(OUT / "横浜店_売上_2025-2026.csv", header, generate_store(rng, "横浜店"), "cp932")
    write_online_xlsx(OUT / "オンライン売上_2025-2026.xlsx", generate_store(rng, "オンラインストア"))
    write_csv(OUT / "エラー確認用_不正データ.csv", header, ERROR_ROWS, "utf-8-sig")
    for p in sorted(OUT.iterdir()):
        print(f"{p.name}: {p.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()
