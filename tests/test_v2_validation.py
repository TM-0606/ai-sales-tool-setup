"""v2 データ検証（salesapp.validation / pipeline）のテスト。"""

import pandas as pd
import pytest
from helpers import HEADER, ROWS, csv_bytes, sample_csv, sample_xlsx, xlsx_bytes

from salesapp import validation
from salesapp.pipeline import FileOptions, load_dataset
from salesapp.validation import parse_dates, parse_ints


def ok(files, **kwargs):
    ds = load_dataset(files, **kwargs)
    assert ds.ok, [str(i) for i in ds.issues]
    return ds


def errors(files, **kwargs):
    ds = load_dataset(files, **kwargs)
    assert not ds.ok and ds.details is None
    return [str(i) for i in ds.errors]


def one_row(date="2026-11-01", product="商品A", qty="1", price="100", name="a.csv"):
    return [(name, csv_bytes(HEADER, [[date, product, qty, price]]))]


# ---- 正規化 -----------------------------------------------------------------


def test_normalized_structure():
    ds = ok([("a.csv", sample_csv())])
    d = ds.details
    assert d.columns.tolist() == ["ファイル名", "シート", "行番号", "日付", "商品名", "数量", "単価", "売上金額"]
    assert d["日付"].dtype.kind == "M"
    assert d["売上金額"].tolist() == [2000, 6000, 1000, 2500, 4000]
    assert d["行番号"].tolist() == [2, 3, 4, 5, 6]
    assert ds.optional_fields == ()


def test_csv_and_excel_give_identical_details():
    csv_ds = ok([("s.csv", sample_csv())])
    xlsx_ds = ok([("s.xlsx", sample_xlsx())])
    cols = ["日付", "商品名", "数量", "単価", "売上金額", "行番号"]
    pd.testing.assert_frame_equal(csv_ds.details[cols], xlsx_ds.details[cols])


def test_shift_jis_csv_and_utf8_give_same_result():
    a = ok([("u.csv", sample_csv())]).details
    b = ok([("s.csv", sample_csv(encoding="cp932"))]).details
    assert a["売上金額"].tolist() == b["売上金額"].tolist()
    assert a["商品名"].tolist() == b["商品名"].tolist()


def test_mixed_csv_and_excel_upload():
    files = [("11月.csv", csv_bytes(HEADER, ROWS[:3])), ("12月.xlsx", xlsx_bytes({"S": [HEADER] + ROWS[3:]}))]
    d = ok(files).details
    assert d["売上金額"].sum() == 15500
    assert d["ファイル名"].tolist() == ["11月.csv"] * 3 + ["12月.xlsx"] * 2
    assert d["シート"].tolist() == [""] * 3 + ["S"] * 2


def test_mapping_is_applied_for_custom_headers():
    header = ["売上日", "品名", "販売数", "販売単価", "店舗名"]
    rows = [r + ["渋谷店"] for r in ROWS]
    ds = ok([("x.xlsx", xlsx_bytes({"S": [header] + rows}))])
    assert ds.optional_fields == ("店舗",)
    assert ds.details["店舗"].unique().tolist() == ["渋谷店"]
    assert ds.details["売上金額"].sum() == 15500


def test_explicit_mapping_overrides_suggestion():
    header = ["日付", "商品名", "数量", "単価", "定価"]
    rows = [r + [9999] for r in ROWS]
    mapping = {"日付": "日付", "商品名": "商品名", "数量": "数量", "単価": "定価"}
    ds = ok([("x.csv", csv_bytes(header, rows))], mappings={tuple(header): mapping})
    assert ds.details["単価"].unique().tolist() == [9999]


def test_missing_required_mapping_is_error():
    msgs = errors([("x.csv", csv_bytes(["売上日", "品名", "メモ"], [["2026-11-01", "A", "x"]]))])
    assert msgs == ["x.csv：列名マッピング：必須項目の列が選ばれていません：数量、単価"]


def test_duplicate_mapping_is_error():
    header = ["日付", "商品名", "数量", "単価"]
    mapping = {"日付": "日付", "商品名": "商品名", "数量": "数量", "単価": "数量"}
    msgs = errors([("x.csv", sample_csv())], mappings={tuple(header): mapping})
    assert "複数の項目（数量、単価）" in msgs[0]


def test_file_options_sheet_and_header_row():
    data = xlsx_bytes({"表紙": [["報告書"]], "明細": [["売上明細"], HEADER] + ROWS})
    ds = ok([("x.xlsx", data)], options={"x.xlsx": FileOptions(sheet="明細", header_row=2)})
    assert ds.details["行番号"].tolist() == [3, 4, 5, 6, 7]


# ---- 日付 -------------------------------------------------------------------


@pytest.mark.parametrize(
    "value, expected",
    [
        ("2026-11-01", "2026-11-01"),
        ("2026/11/01", "2026-11-01"),
        ("2026/1/5", "2026-01-05"),
        ("2026.11.01", "2026-11-01"),
        ("2026-11-01 10:30", "2026-11-01"),
        ("2026-11-01 10:30:15", "2026-11-01"),
        ("2028-02-29", "2028-02-29"),
    ],
)
def test_accepted_date_formats(value, expected):
    d = ok(one_row(date=value)).details
    assert d["日付"].iloc[0].strftime("%Y-%m-%d") == expected


@pytest.mark.parametrize(
    "value",
    ["2026-02-29", "2026-13-01", "2026-00-10", "2026-04-31", "11/01/2026", "20261101", "45962", "令和8年11月1日", "２０２６-１１-０１", "abc", "1899-12-31", "2101-01-01"],
)
def test_invalid_dates_are_errors_with_row_number(value):
    msgs = errors(one_row(date=value))
    assert msgs == [f"a.csv 2行目：日付「{value}」が不正です。2026-11-01 や 2026/11/01 の形式で、実在する日付を入力してください。"]


def test_blank_date():
    assert errors(one_row(date="")) == ["a.csv 2行目：日付が空欄です。"]


def test_parse_dates_vectorized():
    s = pd.Series(["2026-11-01", "bad", "2026/2/3", ""])
    result = parse_dates(s)
    assert result.isna().tolist() == [False, True, False, True]


# ---- 数量・単価 -----------------------------------------------------------------


@pytest.mark.parametrize("value, expected", [("0", 0), ("12", 12), ("1,000", 1000), ("1,234,567", 1234567)])
def test_accepted_integers(value, expected):
    quoted = f'"{value}"' if "," in value else value
    data = f"日付,商品名,数量,単価\n2026-11-01,A,{quoted},1\n".encode()
    assert ok([("a.csv", data)]).details["数量"].iloc[0] == expected


@pytest.mark.parametrize("column", ["数量", "単価"])
@pytest.mark.parametrize("value", ["-1", "1.5", "abc", "１０", "1e3", "10個", "1,00", "▲1", "NaN"])
def test_invalid_numbers(column, value):
    qty, price = (value, "100") if column == "数量" else ("1", value)
    quoted = lambda v: f'"{v}"' if "," in v else v  # noqa: E731
    data = f"日付,商品名,数量,単価\n2026-11-01,A,{quoted(qty)},{quoted(price)}\n".encode()
    msgs = errors([("a.csv", data)])
    assert len(msgs) == 1
    assert msgs[0].startswith(f"a.csv 2行目：{column}「{value}」が不正です。")


def test_excel_decimal_price_is_error():
    data = xlsx_bytes({"S": [HEADER, ["2026-11-01", "A", 1, 99.5]]})
    msgs = errors([("a.xlsx", data)])
    assert msgs[0].startswith("a.xlsx［S］ 2行目：単価「99.5」が不正です。")


@pytest.mark.parametrize("column", ["数量", "単価"])
def test_blank_numbers(column):
    qty, price = ("", "100") if column == "数量" else ("1", "")
    assert errors(one_row(qty=qty, price=price)) == [f"a.csv 2行目：{column}が空欄です。"]


def test_upper_limits():
    assert ok(one_row(qty=str(validation.QUANTITY_MAX), price=str(validation.PRICE_MAX))).ok
    assert "数量「100000000」が不正です" in errors(one_row(qty=str(validation.QUANTITY_MAX + 1)))[0]
    assert "単価「10000000000」が不正です" in errors(one_row(price=str(validation.PRICE_MAX + 1)))[0]
    assert "が不正です" in errors(one_row(price="9" * 40))[0]


def test_max_amount_fits_int64():
    d = ok(one_row(qty=str(validation.QUANTITY_MAX), price=str(validation.PRICE_MAX))).details
    assert int(d["売上金額"].iloc[0]) == validation.QUANTITY_MAX * validation.PRICE_MAX


def test_total_overflow_is_error():
    rows = [["2026-11-01", f"商品{i}", validation.QUANTITY_MAX, validation.PRICE_MAX] for i in range(10)]
    msgs = errors([("a.csv", csv_bytes(HEADER, rows))])
    assert "合計が大きすぎる" in msgs[0]


def test_parse_ints_vectorized():
    s = pd.Series(["1", "-1", "1,000", "", "x"])
    assert parse_ints(s, 10_000).tolist()[:3] == [1, pd.NA, 1000]


# ---- 空白・複数エラー・件数上限 ----------------------------------------------------


def test_blank_product():
    assert errors(one_row(product="")) == ["a.csv 2行目：商品名が空欄です。"]


def test_multiple_errors_in_one_row_all_reported_with_column():
    ds = load_dataset(one_row(date="x", product="", qty="-1", price="a"))
    assert len(ds.errors) == 4
    assert {i.column for i in ds.errors} == {"日付", "商品名", "数量", "単価"}
    assert all(i.row == 2 for i in ds.errors)


def test_errors_use_original_column_names():
    data = csv_bytes(["売上日", "品名", "販売数", "販売単価"], [["2026-13-01", "A", "1", "1"]])
    ds = load_dataset([("a.csv", data)])
    assert ds.errors[0].column == "売上日"


def test_error_count_is_capped(monkeypatch):
    monkeypatch.setattr(validation, "MAX_ISSUES_PER_CHECK", 5)
    rows = [["2026-11-01", "A", "-1", "1"]] * 12
    msgs = errors([("a.csv", csv_bytes(HEADER, rows))])
    assert len(msgs) == 6
    assert msgs[-1] == "a.csv：不正な数量がほかに 7 件あります（表示を省略しました）。"


def test_errors_from_every_file_are_collected():
    files = [
        ("ok.csv", sample_csv()),
        ("bad.csv", csv_bytes(HEADER, [["2026-11-01", "A", "x", "1"]])),
        ("bad.xlsx", xlsx_bytes({"S": [HEADER, ["2026-11-01", "", 1, 1]]})),
        ("empty.csv", b""),
    ]
    msgs = errors(files)
    assert any(m.startswith("bad.csv 2行目") for m in msgs)
    assert any(m.startswith("bad.xlsx［S］ 2行目") for m in msgs)
    assert any(m.startswith("empty.csv") for m in msgs)


# ---- 重複ファイル・重複明細 -----------------------------------------------------------


def test_duplicate_files_are_errors():
    data = sample_csv()
    msgs = errors([("11月.csv", data), ("11月のコピー.csv", data)])
    assert msgs == ["11月のコピー.csv：「11月.csv」と内容がまったく同じファイルです。二重に集計されるのを防ぐため、どちらか一方を外してください。"]


def test_duplicate_rows_are_warned_but_kept():
    rows = ROWS + [ROWS[0]]
    ds = ok([("a.csv", csv_bytes(HEADER, rows))])
    assert len(ds.details) == 6, "重複明細を勝手に削除してはいけない"
    assert ds.details["売上金額"].sum() == 15500 + 2000
    assert len(ds.warnings) == 1
    w = ds.warnings[0]
    assert w.row == 2
    assert "a.csv 7行目" in w.message
    assert "自動では削除しません" in w.message


def test_duplicate_rows_across_files_are_warned():
    ds = ok([("a.csv", csv_bytes(HEADER, ROWS[:2])), ("b.xlsx", xlsx_bytes({"S": [HEADER] + ROWS[1:3]}))])
    assert len(ds.warnings) == 1
    assert "b.xlsx［S］ 2行目" in ds.warnings[0].message


def test_rows_with_different_order_id_are_not_duplicates():
    header = HEADER + ["注文ID"]
    rows = [ROWS[0] + ["A-1"], ROWS[0] + ["A-2"]]
    ds = ok([("a.csv", csv_bytes(header, rows))])
    assert ds.warnings == []
    assert ds.has("注文ID")


# ---- 任意項目 -------------------------------------------------------------------------


def test_optional_field_partially_present_is_disabled_with_warning():
    with_store = csv_bytes(HEADER + ["店舗"], [r + ["本店"] for r in ROWS[:3]])
    without_store = csv_bytes(HEADER, ROWS[3:])
    ds = ok([("a.csv", with_store), ("b.csv", without_store)])
    assert not ds.has("店舗")
    assert "店舗" not in ds.details.columns
    assert "一部のファイルにしかありません" in ds.warnings[0].message


def test_blank_store_becomes_unset_with_warning():
    rows = [ROWS[0] + ["本店"], ROWS[1] + [""]]
    ds = ok([("a.csv", csv_bytes(HEADER + ["店舗"], rows))])
    assert ds.details["店舗"].tolist() == ["本店", "（未設定）"]
    assert "店舗が空欄の行が 1 件" in ds.warnings[0].message


# ---- 数式インジェクション ------------------------------------------------------------------


@pytest.mark.parametrize("name", ["=1+1", "+SUM(A1)", "-2+3", "@cmd", "＝1"])
def test_formula_like_text_is_warned_not_altered(name):
    data = csv_bytes(HEADER, [["2026-11-01", name, 1, 1]])
    ds = ok([("a.csv", data)])
    assert ds.details["商品名"].iloc[0] == name
    assert any("数式として扱われるおそれ" in w.message for w in ds.warnings)


def test_no_files():
    ds = load_dataset([])
    assert not ds.ok
    assert ds.errors[0].message == "読み込めるファイルがありません。"
