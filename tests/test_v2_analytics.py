"""v2 分析（salesapp.analytics）のテスト：集計値の正確性、前月比・前年同月比、フィルター、機能制限。"""

from datetime import date

import pandas as pd
import pytest
from helpers import HEADER, ROWS, csv_bytes, sample_csv

from sales import load_files, monthly_sales, summarize
from salesapp.analytics import (
    compute_kpis,
    filter_details,
    format_rate,
    format_yen,
    monthly_summary,
    previous_year_comparison,
    product_ranking,
    store_comparison,
    store_monthly,
)
from salesapp.pipeline import load_dataset


def dataset(rows, header=HEADER, name="a.csv"):
    ds = load_dataset([(name, csv_bytes(header, rows))])
    assert ds.ok, [str(i) for i in ds.issues]
    return ds


@pytest.fixture
def sample():
    return dataset(ROWS)


# ---- v1 との互換（同じ入力なら同じ数字） ------------------------------------------


def test_kpis_match_v1(sample):
    v1 = load_files([("a.csv", sample_csv())]).details
    s1 = summarize(v1)
    k = compute_kpis(sample.details)
    assert (k.total_sales, k.total_quantity, k.row_count) == (s1.total_sales, s1.total_quantity, s1.row_count) == (15500, 13, 5)


def test_monthly_matches_v1(sample):
    v1 = monthly_sales(load_files([("a.csv", sample_csv())]).details)
    v2 = monthly_summary(sample.details)
    assert v2["年月"].tolist() == v1["年月"].tolist() == ["2026-11", "2026-12"]
    assert v2["売上金額"].tolist() == v1["売上金額"].tolist() == [9000, 6500]


# ---- KPI ---------------------------------------------------------------------------


def test_average_line_amount(sample):
    assert compute_kpis(sample.details).avg_line_amount == 3100


def test_no_order_metrics_without_order_id(sample):
    k = compute_kpis(sample.details, sample.optional_fields)
    assert k.order_count is None and k.avg_order_value is None


def test_order_metrics_with_order_id():
    rows = [r + [oid] for r, oid in zip(ROWS, ["A", "A", "B", "C", "C"])]
    ds = dataset(rows, HEADER + ["注文ID"])
    k = compute_kpis(ds.details, ds.optional_fields)
    assert k.order_count == 3
    assert k.avg_order_value == pytest.approx(15500 / 3)


def test_kpis_of_empty_selection(sample):
    k = compute_kpis(filter_details(sample.details, date(2030, 1, 1), date(2030, 1, 31)))
    assert (k.total_sales, k.row_count, k.avg_line_amount) == (0, 0, None)


# ---- 月別・前月比・前年同月比 --------------------------------------------------------------


def two_years():
    rows = []
    for y in (2025, 2026):
        for m in range(1, 13):
            rows.append([f"{y}-{m:02d}-01", "A", 1, (y - 2024) * 1000 + m * 10])
            rows.append([f"{y}-{m:02d}-28", "B", 1, 0])
    return dataset(rows)


def test_month_over_month_and_year_over_year():
    ds = two_years()
    m = monthly_summary(ds.details).set_index("年月")
    assert m.loc["2026-03", "売上金額"] == 2030
    assert m.loc["2026-03", "前月売上"] == 2020
    assert m.loc["2026-03", "前月比"] == pytest.approx(2030 / 2020 - 1)
    assert m.loc["2026-03", "前年同月売上"] == 1030
    assert m.loc["2026-03", "前年同月比"] == pytest.approx(2030 / 1030 - 1)
    # 最初の月は前月がなく、最初の1年は前年同月がない
    assert pd.isna(m.loc["2025-01", "前月比"])
    assert pd.isna(m.loc["2025-12", "前年同月比"])


def test_comparison_uses_data_outside_display_period():
    ds = two_years()
    m = monthly_summary(ds.details, date(2026, 6, 1), date(2026, 6, 30))
    assert m["年月"].tolist() == ["2026-06"]
    assert m["前月売上"].iloc[0] == 2050  # 表示期間外（5月）のデータで比較する
    assert m["前年同月売上"].iloc[0] == 1060


def test_month_without_data_is_flagged_and_not_compared():
    ds = dataset([["2026-01-01", "A", 1, 100], ["2026-03-01", "A", 1, 300], ["2026-03-31", "A", 1, 0]])
    m = monthly_summary(ds.details).set_index("年月")
    assert m.loc["2026-02", "売上金額"] == 0
    assert "データなし" in m.loc["2026-02", "注記"]
    assert pd.isna(m.loc["2026-03", "前月比"]), "データのない月との比較はしない"


def test_partial_months_are_noted():
    ds = dataset([["2026-01-15", "A", 1, 100], ["2026-02-10", "A", 1, 100]])
    m = monthly_summary(ds.details).set_index("年月")
    assert m.loc["2026-01", "注記"] == "月の途中から"
    assert m.loc["2026-02", "注記"] == "月の途中まで"


def test_zero_previous_month_rate_is_not_computed():
    ds = dataset([["2026-01-01", "A", 0, 100], ["2026-02-01", "A", 1, 100]])
    assert pd.isna(monthly_summary(ds.details)["前月比"].iloc[1])


def test_previous_year_period_comparison():
    ds = two_years()
    current = filter_details(ds.details, date(2026, 1, 1), date(2026, 3, 31))
    cmp = previous_year_comparison(ds.details, date(2026, 1, 1), date(2026, 3, 31), int(current["売上金額"].sum()))
    assert cmp.available
    assert cmp.previous_sales == 1010 + 1020 + 1030
    assert cmp.change_rate == pytest.approx((2010 + 2020 + 2030) / 3060 - 1)


def test_previous_year_not_available_outside_data():
    ds = two_years()
    cmp = previous_year_comparison(ds.details, date(2025, 1, 1), date(2025, 3, 31), 1)
    assert not cmp.available and cmp.change_rate is None


def test_previous_year_leap_day():
    ds = dataset([["2027-02-28", "A", 1, 100], ["2028-02-29", "A", 1, 200]])
    cmp = previous_year_comparison(ds.details, date(2028, 2, 29), date(2028, 2, 29), 200)
    assert cmp.available and cmp.previous_sales == 100


# ---- ランキング・店舗別 -----------------------------------------------------------------


def test_product_ranking(sample):
    r = product_ranking(sample.details)
    assert r["商品名"].tolist() == ["商品B", "商品A", "商品C"]
    assert r["売上金額"].tolist() == [10000, 3000, 2500]
    assert r["販売数量"].tolist() == [5, 3, 5]
    assert r["順位"].tolist() == [1, 2, 3]
    assert r["構成比"].sum() == pytest.approx(1.0)
    assert r["売上金額"].sum() == 15500
    assert product_ranking(sample.details, top=2)["商品名"].tolist() == ["商品B", "商品A"]


def test_ranking_ties_share_rank():
    ds = dataset([["2026-01-01", "Y", 1, 100], ["2026-01-01", "X", 1, 100], ["2026-01-01", "Z", 1, 50]])
    r = product_ranking(ds.details)
    assert r["商品名"].tolist() == ["X", "Y", "Z"]
    assert r["順位"].tolist() == [1, 1, 3]


def test_store_features_disabled_without_store_column(sample):
    assert store_comparison(sample.details) is None
    assert store_monthly(sample.details) is None


def test_store_comparison_and_filter():
    rows = [r + [s] for r, s in zip(ROWS, ["本店", "駅前店", "本店", "駅前店", "本店"])]
    ds = dataset(rows, HEADER + ["店舗"])
    s = store_comparison(ds.details)
    assert s.set_index("店舗")["売上金額"].to_dict() == {"本店": 2000 + 1000 + 4000, "駅前店": 6000 + 2500}
    only = filter_details(ds.details, stores=["駅前店"])
    assert compute_kpis(only).total_sales == 8500
    sm = store_monthly(ds.details)
    assert sm["売上金額"].sum() == 15500


def test_period_filter_includes_both_ends(sample):
    d = filter_details(sample.details, date(2026, 11, 2), date(2026, 12, 1))
    assert d["売上金額"].tolist() == [6000, 1000, 2500]


# ---- 表示形式 --------------------------------------------------------------------------


def test_formatters():
    assert format_rate(0.1234) == "+12.3%"
    assert format_rate(-0.05) == "-5.0%"
    assert format_rate(None) == "—"
    assert format_rate(float("nan")) == "—"
    assert format_yen(15500) == "15,500 円"
    assert format_yen(None) == "—"
