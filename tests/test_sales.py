"""sales.py のテスト（SPEC.md 8章に対応）。"""

import io
from datetime import date
from pathlib import Path

import pandas as pd
import pytest

from sales import excel_filename, load_files, monthly_sales, summarize, to_excel

SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"
HEADER = "日付,商品名,数量,単価\n"
ROWS_NOV = "2026-11-01,商品A,2,1000\n2026-11-02,商品B,3,2000\n2026-11-15,商品A,1,1000\n"
ROWS_DEC = "2026-12-01,商品C,5,500\n2026-12-03,商品B,2,2000\n"
SAMPLE = HEADER + ROWS_NOV + ROWS_DEC


def utf8(text: str) -> bytes:
    return text.encode("utf-8")


def load_ok(*files: tuple[str, bytes]) -> pd.DataFrame:
    result = load_files(list(files))
    assert result.ok, result.errors
    return result.details


def load_errors(text_or_bytes, name: str = "sales.csv") -> list[str]:
    data = text_or_bytes if isinstance(text_or_bytes, bytes) else utf8(text_or_bytes)
    result = load_files([(name, data)])
    assert not result.ok
    assert result.details is None
    return result.errors


def assert_expected_totals(details: pd.DataFrame) -> None:
    summary = summarize(details)
    assert summary.total_sales == 15500
    assert summary.total_quantity == 13
    assert summary.row_count == 5
    monthly = monthly_sales(details)
    assert monthly["年月"].tolist() == ["2026-11", "2026-12"]
    assert monthly["売上金額"].tolist() == [9000, 6500]


# ---- 受け入れテスト ----------------------------------------------------


def test_acceptance_with_specified_data():
    assert_expected_totals(load_ok(("sales.csv", utf8(SAMPLE))))


def test_sample_data_file_matches_expected():
    with open(SAMPLE_DIR / "sales_sample.csv", "rb") as f:
        assert_expected_totals(load_ok(("sales_sample.csv", f.read())))


def test_multi_sample_files_match_expected():
    files = sorted((SAMPLE_DIR / "multi").glob("*.csv"))
    assert [f.name for f in files] == ["sales_2026-11.csv", "sales_2026-12.csv"]
    assert_expected_totals(load_ok(*[(f.name, f.read_bytes()) for f in files]))


def test_sales_amount_is_quantity_times_price():
    details = load_ok(("sales.csv", utf8(SAMPLE)))
    assert details["売上金額"].tolist() == [2000, 6000, 1000, 2500, 4000]


# ---- 複数ファイル ------------------------------------------------------


def test_multiple_files_are_combined():
    details = load_ok(
        ("11月.csv", utf8(HEADER + ROWS_NOV)),
        ("12月.csv", utf8(HEADER + ROWS_DEC)),
    )
    assert_expected_totals(details)
    assert details["ファイル名"].tolist() == ["11月.csv"] * 3 + ["12月.csv"] * 2


def test_errors_from_all_files_are_reported_together():
    result = load_files(
        [
            ("a.csv", utf8(HEADER + "2026-11-01,商品A,-1,1000\n")),
            ("b.csv", utf8(HEADER + "2026-11-01,商品A,1,1.5\n")),
        ]
    )
    assert result.details is None
    assert len(result.errors) == 2
    assert result.errors[0].startswith("a.csv 2行目")
    assert result.errors[1].startswith("b.csv 2行目")


def test_one_bad_file_stops_whole_aggregation():
    result = load_files(
        [("ok.csv", utf8(SAMPLE)), ("bad.csv", utf8(HEADER + "2026/11/01,商品A,1,1\n"))]
    )
    assert result.details is None


def test_no_files():
    assert load_files([]).errors == ["CSVファイルが選択されていません。"]


# ---- 受け付ける入力 ----------------------------------------------------


def test_utf8_with_bom():
    assert_expected_totals(load_ok(("bom.csv", SAMPLE.encode("utf-8-sig"))))


def test_column_order_and_extra_columns():
    text = "単価,備考,数量,商品名,日付\n1000,メモ,2,商品A,2026-11-01\n"
    details = load_ok(("x.csv", utf8(text)))
    assert details["売上金額"].tolist() == [2000]


def test_spaces_around_headers_and_values_are_ignored():
    text = " 日付 , 商品名 ,数量,単価\n 2026-11-01 , 商品A , 2 , 1000 \n"
    details = load_ok(("x.csv", utf8(text)))
    assert details.loc[0, "商品名"] == "商品A"
    assert details.loc[0, "売上金額"] == 2000


def test_zero_quantity_and_price_are_allowed():
    details = load_ok(("x.csv", utf8(HEADER + "2026-11-01,商品A,0,1000\n2026-11-02,商品B,3,0\n")))
    assert summarize(details).total_sales == 0
    assert summarize(details).row_count == 2


def test_blank_lines_are_ignored_and_line_numbers_kept():
    text = HEADER + "2026-11-01,商品A,1,100\n\n2026-11-02,商品B,x,100\n\n"
    errors = load_errors(text)
    assert errors == ["sales.csv 4行目：数量「x」が不正です。0以上の整数を入力してください。"]


def test_large_numbers_do_not_overflow():
    details = load_ok(("x.csv", utf8(HEADER + "2026-11-01,商品A,10000000000,10000000000\n")))
    assert summarize(details).total_sales == 10**20


# ---- 不正データ（E1〜E8） ----------------------------------------------


def test_e1_not_utf8():
    errors = load_errors(SAMPLE.encode("cp932"))
    assert errors == ["sales.csv：文字コードがUTF-8ではありません。UTF-8で保存し直してください。"]


@pytest.mark.parametrize("text", ["", "   \n", HEADER, HEADER + "\n\n"])
def test_e2_no_data(text):
    assert load_errors(text) == ["sales.csv：データがありません。"]


def test_e3_missing_columns():
    errors = load_errors("日付,商品名\n2026-11-01,商品A\n")
    assert errors == ["sales.csv：必須列がありません（数量、単価）。"]


@pytest.mark.parametrize(
    "value", ["2026/11/01", "2026-2-1", "2026-02-30", "2026-13-01", "20261101", "abc", ""]
)
def test_e4_invalid_date(value):
    errors = load_errors(HEADER + f"{value},商品A,1,100\n")
    assert errors == [
        f"sales.csv 2行目：日付「{value}」が不正です。YYYY-MM-DD形式の実在する日付を入力してください。"
    ]


def test_e4_leap_day_is_valid():
    load_ok(("x.csv", utf8(HEADER + "2028-02-29,商品A,1,100\n")))


def test_e5_empty_product_name():
    errors = load_errors(HEADER + "2026-11-01,  ,1,100\n")
    assert errors == ["sales.csv 2行目：商品名が空欄です。"]


@pytest.mark.parametrize("column", ["数量", "単価"])
@pytest.mark.parametrize("value", ["-1", "1.5", "abc", "1,000", "", "１０"])
def test_e6_e7_invalid_integer(column, value):
    quantity, price = (value, "100") if column == "数量" else ("1", value)
    cell = lambda v: f'"{v}"' if "," in v else v  # noqa: E731  カンマを含む値は引用符で囲む
    errors = load_errors(HEADER + f"2026-11-01,商品A,{cell(quantity)},{cell(price)}\n")
    assert errors == [f"sales.csv 2行目：{column}「{value}」が不正です。0以上の整数を入力してください。"]


@pytest.mark.parametrize(
    "row, count", [("2026-11-01,商品A,1,100,余分,さらに余分", 6), ("2026-11-01,商品A,1", 3)]
)
def test_e8_column_count_mismatch(row, count):
    errors = load_errors(HEADER + "2026-11-01,商品A,1,100\n" + row + "\n")
    assert errors == [
        f"sales.csv 3行目：CSVの形式が正しくありません（列の数が見出しと一致しません：見出し4列、この行{count}列）。"
    ]


def test_e8_broken_quotes():
    errors = load_errors(HEADER + '2026-11-01,"商品"A,1,100\n')
    assert errors == ["sales.csv：CSVの形式が正しくありません。"]


def test_quoted_multiline_value_keeps_line_numbers():
    text = HEADER + '2026-11-01,"商品\nA",1,100\n2026-11-02,商品B,x,100\n'
    assert load_errors(text) == ["sales.csv 4行目：数量「x」が不正です。0以上の整数を入力してください。"]


def test_multiple_errors_in_one_row_are_all_reported():
    errors = load_errors(HEADER + "2026/11/01,,-1,abc\n")
    assert len(errors) == 4
    assert all(e.startswith("sales.csv 2行目：") for e in errors)


def test_error_sample_file_reports_errors():
    with open(SAMPLE_DIR / "sales_error_sample.csv", "rb") as f:
        result = load_files([("sales_error_sample.csv", f.read())])
    assert not result.ok
    assert len(result.errors) == 5


# ---- Excel出力 ---------------------------------------------------------


def test_excel_has_three_sheets_matching_summary():
    details = load_ok(("sales.csv", utf8(SAMPLE)))
    sheets = pd.read_excel(io.BytesIO(to_excel(details)), sheet_name=None, dtype={"日付": str})
    assert list(sheets) == ["集計", "月別売上", "明細"]

    assert sheets["集計"]["項目"].tolist() == ["売上合計", "販売数量", "明細件数"]
    assert sheets["集計"]["値"].tolist() == [15500, 13, 5]
    assert sheets["月別売上"]["売上金額"].tolist() == [9000, 6500]

    detail_sheet = sheets["明細"]
    assert detail_sheet.columns.tolist() == ["ファイル名", "日付", "商品名", "数量", "単価", "売上金額"]
    assert detail_sheet["日付"].tolist()[0] == "2026-11-01"
    assert detail_sheet["売上金額"].sum() == 15500


def test_excel_cell_types_and_every_detail_value():
    """明細シートの全セルが入力どおりで、数値は数値型（Excelでそのまま計算できる）であること。"""
    import openpyxl

    details = load_ok(("sales.csv", utf8(SAMPLE)))
    workbook = openpyxl.load_workbook(io.BytesIO(to_excel(details)))

    detail_rows = list(workbook["明細"].iter_rows(min_row=2, values_only=True))
    assert detail_rows == [
        ("sales.csv", "2026-11-01", "商品A", 2, 1000, 2000),
        ("sales.csv", "2026-11-02", "商品B", 3, 2000, 6000),
        ("sales.csv", "2026-11-15", "商品A", 1, 1000, 1000),
        ("sales.csv", "2026-12-01", "商品C", 5, 500, 2500),
        ("sales.csv", "2026-12-03", "商品B", 2, 2000, 4000),
    ]
    for row in workbook["明細"].iter_rows(min_row=2, min_col=4, max_col=6):
        assert all(cell.data_type == "n" for cell in row)

    assert list(workbook["集計"].iter_rows(values_only=True)) == [
        ("項目", "値"),
        ("売上合計", 15500),
        ("販売数量", 13),
        ("明細件数", 5),
    ]
    assert list(workbook["月別売上"].iter_rows(values_only=True)) == [
        ("年月", "売上金額"),
        ("2026-11", 9000),
        ("2026-12", 6500),
    ]


def test_excel_filename():
    assert excel_filename(date(2026, 12, 9)) == "売上集計_20261209.xlsx"
