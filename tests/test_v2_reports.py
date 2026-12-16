"""v2 レポート（Excel・PDF）のテスト：画面と同じ数値、日本語、数式インジェクション対策。"""

import io
from datetime import date, datetime

import openpyxl
import pytest
from helpers import HEADER, ROWS, csv_bytes
from pypdf import PdfReader

from salesapp.pipeline import load_dataset
from salesapp.reports import prepare_report, report_filename, to_excel_report, to_pdf_report

CREATED = datetime(2026, 12, 16, 9, 30)


def make_report(rows=ROWS, header=HEADER, start=date(2026, 11, 1), end=date(2026, 12, 31), stores=None):
    ds = load_dataset([("a.csv", csv_bytes(header, rows))])
    assert ds.ok, [str(i) for i in ds.issues]
    return prepare_report(
        ds.details, start, end, stores=stores, optional_fields=ds.optional_fields, source_files=["a.csv"], created_at=CREATED
    )


def store_rows():
    return [r + [s] for r, s in zip(ROWS, ["本店", "駅前店", "本店", "駅前店", "本店"])]


def pdf_text(data: bytes) -> str:
    return "\n".join(page.extract_text() for page in PdfReader(io.BytesIO(data)).pages)


# ---- Excel ----------------------------------------------------------------------


def test_excel_report_sheets_and_values_match_report_data():
    report = make_report()
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(report)))
    assert wb.sheetnames == ["概要", "月別売上", "商品別ランキング", "明細"]

    summary = {r[0]: r[1] for r in wb["概要"].iter_rows(values_only=True) if r[0]}
    assert summary["対象期間"] == "2026-11-01 〜 2026-12-31"
    assert summary["作成日時"] == "2026-12-16 09:30"
    assert summary["総売上"] == report.kpis.total_sales == 15500
    assert summary["売上明細件数"] == 5
    assert summary["販売数量"] == 13
    assert summary["平均明細金額（1明細あたり）"] == 3100
    assert "注文件数" not in summary, "注文IDがないのに注文系の指標を出してはいけない"

    monthly = list(wb["月別売上"].iter_rows(min_row=2, values_only=True))
    assert [(r[0], r[1]) for r in monthly] == [("2026-11", 9000), ("2026-12", 6500)]
    assert monthly[1][4] == pytest.approx(6500 / 9000 - 1)  # 前月比
    assert monthly[0][4] is None

    ranking = list(wb["商品別ランキング"].iter_rows(min_row=2, values_only=True))
    assert [(r[0], r[1], r[2]) for r in ranking] == [(1, "商品B", 10000), (2, "商品A", 3000), (3, "商品C", 2500)]

    detail = list(wb["明細"].iter_rows(min_row=2, values_only=True))
    assert len(detail) == 5
    assert detail[0][3] == datetime(2026, 11, 1)  # 日付はExcelの日付セル
    assert sum(r[7] for r in detail) == 15500


def test_excel_report_has_charts():
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(make_report(store_rows(), HEADER + ["店舗"]))))
    assert wb.sheetnames == ["概要", "月別売上", "商品別ランキング", "店舗別", "明細"]
    # openpyxl は読み込み時にグラフを保持しないため、ZIP内のグラフ部品の数で確認する
    import zipfile

    names = zipfile.ZipFile(io.BytesIO(to_excel_report(make_report(store_rows(), HEADER + ["店舗"])))).namelist()
    assert len([n for n in names if n.startswith("xl/charts/chart")]) == 3


def test_excel_report_period_filter_matches_screen_numbers():
    report = make_report(start=date(2026, 12, 1), end=date(2026, 12, 31))
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(report)))
    summary = {r[0]: r[1] for r in wb["概要"].iter_rows(values_only=True) if r[0]}
    assert summary["総売上"] == 6500
    assert [r[0] for r in wb["月別売上"].iter_rows(min_row=2, values_only=True)] == ["2026-12"]


def test_excel_report_store_filter():
    report = make_report(store_rows(), HEADER + ["店舗"], stores=["駅前店"])
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(report)))
    summary = {r[0]: r[1] for r in wb["概要"].iter_rows(values_only=True) if r[0]}
    assert summary["店舗"] == "駅前店"
    assert summary["総売上"] == 8500


def test_excel_report_order_metrics_when_order_id_exists():
    rows = [r + [o] for r, o in zip(ROWS, ["A", "A", "B", "C", "C"])]
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(make_report(rows, HEADER + ["注文ID"]))))
    summary = {r[0]: r[1] for r in wb["概要"].iter_rows(values_only=True) if r[0]}
    assert summary["注文件数"] == 3
    assert summary["平均注文額（1注文あたり）"] == round(15500 / 3)


DANGEROUS = ["=1+1", '=HYPERLINK("http://example.com","x")', "+1", "-1+1", "@SUM(1)", "＝1"]


def test_excel_report_never_contains_formulas():
    rows = [["2026-11-01", name, 1, 100] for name in DANGEROUS]
    data = to_excel_report(make_report(rows, start=date(2026, 11, 1), end=date(2026, 11, 30)))
    wb = openpyxl.load_workbook(io.BytesIO(data))
    seen = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                assert cell.data_type != "f", f"{ws.title}!{cell.coordinate} が数式になっている"
                if cell.value in DANGEROUS:
                    seen.add(cell.value)
                    assert cell.quotePrefix is True
    assert seen == set(DANGEROUS), "値が変わってはいけない"


def test_excel_report_empty_period():
    report = make_report(start=date(2030, 1, 1), end=date(2030, 1, 31))
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(report)))
    summary = {r[0]: r[1] for r in wb["概要"].iter_rows(values_only=True) if r[0]}
    assert summary["総売上"] == 0
    assert summary["平均明細金額（1明細あたり）"] is None


# ---- PDF -----------------------------------------------------------------------


def test_pdf_report_contains_japanese_text_and_numbers():
    data = to_pdf_report(make_report())
    assert data.startswith(b"%PDF")
    text = pdf_text(data)
    for expected in ["売上分析レポート", "2026-11-01 〜 2026-12-31", "2026-12-16 09:30", "総売上", "15,500 円", "商品B", "10,000", "月別売上", "9,000", "6,500", "-27.8%"]:
        assert expected in text, f"PDFに「{expected}」がない"
    assert "注文件数" not in text


def test_pdf_embeds_japanese_font():
    reader = PdfReader(io.BytesIO(to_pdf_report(make_report())))
    fonts = reader.pages[0]["/Resources"]["/Font"]
    descriptors = [f.get_object()["/DescendantFonts"][0].get_object().get("/FontDescriptor") if "/DescendantFonts" in f.get_object() else f.get_object().get("/FontDescriptor") for f in fonts.values()]
    embedded = [d for d in descriptors if d is not None and ("/FontFile2" in d.get_object())]
    assert embedded, "日本語フォントが埋め込まれていない（閲覧環境によって文字化けする）"


def test_pdf_report_with_stores():
    text = pdf_text(to_pdf_report(make_report(store_rows(), HEADER + ["店舗"])))
    assert "店舗別売上" in text and "駅前店" in text and "8,500" in text


def test_pdf_escapes_markup_in_data():
    rows = [["2026-11-01", "<b>太字</b>&<link href='http://example.com'>x</link>", 1, 100]]
    text = pdf_text(to_pdf_report(make_report(rows, start=date(2026, 11, 1), end=date(2026, 11, 30))))
    assert "<b>太字</b>&" in text


def test_pdf_many_products_and_months():
    rows = [[f"{2025 + (i // 12) % 2}-{(i % 12) + 1:02d}-01", f"商品{i:03d}", 1, i + 1] for i in range(60)]
    report = make_report(rows, start=date(2025, 1, 1), end=date(2026, 12, 31))
    text = pdf_text(to_pdf_report(report))
    assert "ほか 40 商品" in text


def test_pdf_empty_period():
    text = pdf_text(to_pdf_report(make_report(start=date(2030, 1, 1), end=date(2030, 1, 31))))
    assert "対象期間にデータがありません" in text


def test_report_filename():
    assert report_filename("pdf", datetime(2026, 12, 16, 9, 5)) == "売上レポート_20261216_0905.pdf"


def test_excel_report_can_omit_details_without_changing_numbers():
    report = make_report()
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(report, include_details=False)))
    assert "明細" not in wb.sheetnames
    summary = {r[0]: r[1] for r in wb["概要"].iter_rows(values_only=True) if r[0]}
    assert summary["明細シート"].startswith("省略")
    assert summary["総売上"] == 15500
