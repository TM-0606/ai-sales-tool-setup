"""売上分析：KPI、月別推移（前月比・前年同月比）、商品別ランキング、店舗別比較。

画面・Excelレポート・PDFレポート・AIコメントはすべてこのモジュールの結果を使う。
同じ関数の結果を使うことで、画面とレポートの数値が必ず一致する。

誤解を招く指標を作らないための方針
- 「平均注文額」は注文ID（伝票番号など）があるときだけ計算する。ない場合は
  「平均明細金額（1明細あたり）」だけを出す（明細＝注文とは限らないため）。
- 比較元の月にデータがない場合、前月比・前年同月比は「算出不可」とし、0円との比較はしない。
- データ期間の最初と最後の月が月の途中までしかない場合は、その旨を注記する。
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date

import pandas as pd

from .mapping import ORDER_ID, STORE

UNSET = "（未設定）"
NOTE_NO_DATA = "データなし"
NOTE_PARTIAL_START = "月の途中から"
NOTE_PARTIAL_END = "月の途中まで"


@dataclass(frozen=True)
class Kpis:
    total_sales: int
    row_count: int
    total_quantity: int
    avg_line_amount: float | None  # 1明細あたりの平均売上金額
    order_count: int | None = None  # 注文IDがあるときだけ
    avg_order_value: float | None = None  # 注文IDがあるときだけ


@dataclass(frozen=True)
class PeriodComparison:
    """前年同期との比較。比較元の期間がデータの範囲外なら available=False。"""

    available: bool
    previous_sales: int | None = None
    change_rate: float | None = None  # 0.1 = +10%
    previous_start: date | None = None
    previous_end: date | None = None


def to_date(value) -> date:
    return pd.Timestamp(value).date()


def date_range(details: pd.DataFrame) -> tuple[date, date]:
    return to_date(details["日付"].min()), to_date(details["日付"].max())


def filter_details(
    details: pd.DataFrame,
    start: date | None = None,
    end: date | None = None,
    stores: list[str] | None = None,
) -> pd.DataFrame:
    """期間（開始日・終了日を含む）と店舗で絞り込む。stores が None なら全店舗。"""
    mask = pd.Series(True, index=details.index)
    if start is not None:
        mask &= details["日付"] >= pd.Timestamp(start)
    if end is not None:
        mask &= details["日付"] <= pd.Timestamp(end)
    if stores is not None and STORE in details.columns:
        mask &= details[STORE].isin(stores)
    return details.loc[mask]


def compute_kpis(details: pd.DataFrame, optional_fields: tuple[str, ...] = ()) -> Kpis:
    total = int(details["売上金額"].sum())
    rows = len(details)
    order_count = avg_order = None
    if ORDER_ID in optional_fields and ORDER_ID in details.columns:
        order_count = int(details[ORDER_ID].nunique())
        avg_order = total / order_count if order_count else None
    return Kpis(
        total_sales=total,
        row_count=rows,
        total_quantity=int(details["数量"].sum()),
        avg_line_amount=total / rows if rows else None,
        order_count=order_count,
        avg_order_value=avg_order,
    )


def _rate(current, previous) -> float | None:
    if previous is None or pd.isna(previous) or previous == 0 or current is None or pd.isna(current):
        return None
    return float(current) / float(previous) - 1.0


def monthly_summary(base: pd.DataFrame, start: date | None = None, end: date | None = None) -> pd.DataFrame:
    """月別の売上と前月比・前年同月比。

    base は比較の元になる明細（期間で絞り込む前のもの）。前月・前年同月が表示期間の外に
    あっても、データがあれば比較できるようにするため。表示する月は start〜end の月。
    """
    columns = ["年月", "売上金額", "販売数量", "明細件数", "前月売上", "前月比", "前年同月売上", "前年同月比", "注記"]
    if base.empty:
        return pd.DataFrame(columns=columns)

    period = base["日付"].dt.to_period("M")
    grouped = base.groupby(period).agg(売上金額=("売上金額", "sum"), 販売数量=("数量", "sum"), 明細件数=("売上金額", "size"))
    first, last = period.min(), period.max()
    months = pd.period_range(first, last, freq="M")
    monthly = grouped.reindex(months)
    has_data = monthly["明細件数"].notna()
    monthly = monthly.fillna(0).astype("int64")

    sales = monthly["売上金額"].where(has_data)
    prev = sales.shift(1)
    yoy = pd.Series([sales.get(m - 12) for m in months], index=months, dtype="float64")

    out = pd.DataFrame(
        {
            "年月": [m.strftime("%Y-%m") for m in months],
            "売上金額": monthly["売上金額"].to_numpy(),
            "販売数量": monthly["販売数量"].to_numpy(),
            "明細件数": monthly["明細件数"].to_numpy(),
            "前月売上": prev.to_numpy(),
            "前月比": pd.array([_rate(c, p) for c, p in zip(sales, prev)], dtype="float64"),
            "前年同月売上": yoy.to_numpy(),
            "前年同月比": pd.array([_rate(c, p) for c, p in zip(sales, yoy)], dtype="float64"),
            "注記": "",
        }
    )
    notes = []
    min_day, max_day = base["日付"].min(), base["日付"].max()
    for m, ok in zip(months, has_data):
        note = []
        if not ok:
            note.append(NOTE_NO_DATA)
        if m == first and min_day.day != 1:
            note.append(NOTE_PARTIAL_START)
        if m == last and max_day.day != max_day.days_in_month:
            note.append(NOTE_PARTIAL_END)
        notes.append("・".join(note))
    out["注記"] = notes

    if start is not None:
        out = out[out["年月"] >= pd.Timestamp(start).strftime("%Y-%m")]
    if end is not None:
        out = out[out["年月"] <= pd.Timestamp(end).strftime("%Y-%m")]
    return out.reset_index(drop=True)


def _share(frame: pd.DataFrame) -> pd.Series:
    total = frame["売上金額"].sum()
    return frame["売上金額"] / total if total else 0.0


def group_summary(details: pd.DataFrame, key: str) -> pd.DataFrame:
    """指定した列（商品名・店舗など）ごとの売上。売上金額の大きい順（同額は名前順）。"""
    grouped = (
        details.groupby(key, as_index=False)
        .agg(売上金額=("売上金額", "sum"), 販売数量=("数量", "sum"), 明細件数=("売上金額", "size"))
        .sort_values(["売上金額", key], ascending=[False, True], ignore_index=True)
    )
    grouped.insert(0, "順位", grouped["売上金額"].rank(method="min", ascending=False).astype("int64"))
    grouped["構成比"] = _share(grouped)
    grouped["平均明細金額"] = grouped["売上金額"] / grouped["明細件数"]
    return grouped


def product_ranking(details: pd.DataFrame, top: int | None = None) -> pd.DataFrame:
    ranking = group_summary(details, "商品名")
    return ranking.head(top) if top else ranking


def store_comparison(details: pd.DataFrame) -> pd.DataFrame | None:
    """店舗別の売上。店舗列がないデータでは None（機能を制限する）。"""
    if STORE not in details.columns:
        return None
    return group_summary(details, STORE)


def store_monthly(details: pd.DataFrame) -> pd.DataFrame | None:
    """店舗×月の売上（グラフ用、縦長形式）。"""
    if STORE not in details.columns:
        return None
    return (
        details.assign(年月=details["日付"].dt.strftime("%Y-%m"))
        .groupby(["年月", STORE], as_index=False)["売上金額"]
        .sum()
        .sort_values(["年月", STORE], ignore_index=True)
    )


def previous_year_comparison(base: pd.DataFrame, start: date, end: date, current_sales: int) -> PeriodComparison:
    """表示期間と、その1年前の同じ期間を比べる。1年前の期間全体がデータの範囲内のときだけ算出する。"""
    prev_start = (pd.Timestamp(start) - pd.DateOffset(years=1)).date()
    prev_end = (pd.Timestamp(end) - pd.DateOffset(years=1)).date()
    if base.empty:
        return PeriodComparison(False, previous_start=prev_start, previous_end=prev_end)
    data_start, data_end = date_range(base)
    if prev_start < data_start or prev_end > data_end:
        return PeriodComparison(False, previous_start=prev_start, previous_end=prev_end)
    previous = int(filter_details(base, prev_start, prev_end)["売上金額"].sum())
    return PeriodComparison(True, previous, _rate(current_sales, previous), prev_start, prev_end)


def format_rate(rate: float | None) -> str:
    """+12.3% の形式。算出できない場合は「—」。"""
    if rate is None or pd.isna(rate):
        return "—"
    return f"{rate:+.1%}"


def format_yen(value) -> str:
    if value is None or pd.isna(value):
        return "—"
    return f"{round(value):,} 円"
