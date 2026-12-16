"""v2 読込（salesapp.loader）のテスト：CSV・Excel・文字コード・破損ファイル・安全性。"""

import io
import zipfile

import pytest
from helpers import HEADER, ROWS, csv_bytes, sample_csv, sample_xlsx, xlsx_bytes

from salesapp import loader
from salesapp.loader import list_sheets, read_file


def ok_table(name, data, **kwargs):
    result = read_file(name, data, **kwargs)
    assert result.ok, [str(i) for i in result.issues]
    return result.table


def error_messages(name, data, **kwargs):
    result = read_file(name, data, **kwargs)
    assert not result.ok
    return [str(i) for i in result.issues if i.is_error]


# ---- CSV ------------------------------------------------------------------


def test_csv_utf8_reads_header_rows_and_line_numbers():
    table = ok_table("a.csv", sample_csv())
    assert table.header == HEADER
    assert table.rows[0] == ["2026-11-01", "商品A", "2", "1000"]
    assert table.line_numbers == [2, 3, 4, 5, 6]
    assert table.encoding == "utf-8"
    assert table.sheet is None


@pytest.mark.parametrize("encoding", ["cp932", "shift_jis"])
def test_csv_shift_jis_is_auto_detected(encoding):
    table = ok_table("sjis.csv", sample_csv(encoding=encoding))
    assert table.header == HEADER
    assert table.rows[0][1] == "商品A"
    assert table.encoding == "cp932"


def test_csv_bom_utf8():
    table = ok_table("bom.csv", sample_csv(encoding="utf-8-sig"))
    assert table.header[0] == "日付"


def test_csv_explicit_encoding_mismatch_is_reported():
    messages = error_messages("a.csv", sample_csv(encoding="cp932"), encoding="utf-8")
    assert messages == ["a.csv：文字コード「UTF-8」として読み込めません。文字コードの指定を確認してください。"]


def test_csv_utf16_is_rejected_with_guidance():
    messages = error_messages("a.csv", sample_csv(encoding="utf-16"))
    assert "UTF-16" in messages[0]


def test_csv_blank_lines_keep_original_line_numbers():
    data = "日付,商品名,数量,単価\n\n2026-11-01,A,1,1\n\n\n2026-11-02,B,1,1\n".encode()
    assert ok_table("a.csv", data).line_numbers == [3, 6]


def test_csv_header_row_can_be_specified():
    data = "売上明細表\n作成：経理部\n日付,商品名,数量,単価\n2026-11-01,A,1,1\n".encode()
    table = ok_table("a.csv", data, header_row=3)
    assert table.header == HEADER
    assert table.line_numbers == [4]


def test_csv_column_count_mismatch_has_row_number():
    data = "日付,商品名,数量,単価\n2026-11-01,A,1,1\n2026-11-02,B,1,000,1\n".encode()
    assert error_messages("a.csv", data) == [
        'a.csv 3行目：列の数が見出しと一致しません（見出し4列、この行5列）。値にカンマが含まれる場合は " で囲んでください。'
    ]


def test_csv_broken_quote_is_reported():
    data = '日付,商品名,数量,単価\n2026-11-01,"A"B,1,1\n'.encode()
    assert "CSVの形式が正しくありません" in error_messages("a.csv", data)[0]


@pytest.mark.parametrize(
    "data, expected",
    [
        (b"", "データがありません（0バイトのファイルです）。"),
        (b"\n\n  \n", "データがありません（空のファイルです）。"),
        ("日付,商品名,数量,単価\n".encode(), "データがありません（見出し行のみです）。"),
        ("日付,商品名,数量,単価\n,,,\n".encode(), "データがありません（見出し行のみです）。"),
    ],
    ids=["0バイト", "空行のみ", "見出しのみ", "見出し＋空の行"],
)
def test_csv_empty_files(data, expected):
    assert error_messages("e.csv", data) == [f"e.csv：{expected}"]


def test_csv_that_is_actually_excel_is_rejected():
    assert "Excelなどのファイル" in error_messages("fake.csv", sample_xlsx())[0]


def test_csv_duplicate_header_is_error():
    data = "日付,商品名,数量,数量,単価\n2026-11-01,A,1,2,1\n".encode()
    messages = error_messages("a.csv", data)
    assert messages == ["a.csv：見出し「数量」が3列目と4列目に重複しています。どちらを使うか判断できないため、列名を変更してください。"]


def test_csv_empty_header_with_values_is_warning():
    result = read_file("a.csv", "日付,商品名,数量,単価,\n2026-11-01,A,1,1,メモ\n".encode())
    assert result.ok
    assert [i.severity for i in result.issues] == ["警告"]


def test_csv_row_limit(monkeypatch):
    monkeypatch.setattr(loader, "MAX_ROWS_PER_FILE", 3)
    assert "行数が上限" in error_messages("a.csv", sample_csv())[0]


def test_file_size_limit(monkeypatch):
    monkeypatch.setattr(loader, "MAX_FILE_BYTES", 10)
    assert "ファイルサイズが上限" in error_messages("a.csv", sample_csv())[0]
    assert "ファイルサイズが上限" in error_messages("a.xlsx", sample_xlsx())[0]


# ---- Excel ----------------------------------------------------------------


def test_excel_reads_dates_and_integers_as_text():
    table = ok_table("a.xlsx", sample_xlsx())
    assert table.sheet == "売上"
    assert table.header == HEADER
    assert table.rows[0] == ["2026-11-01", "商品A", "2", "1000"]
    assert table.line_numbers == [2, 3, 4, 5, 6]


def test_excel_same_values_as_csv():
    csv_table = ok_table("a.csv", sample_csv())
    xlsx_table = ok_table("a.xlsx", sample_xlsx())
    assert csv_table.header == xlsx_table.header
    assert csv_table.rows == xlsx_table.rows


def test_excel_sheet_selection_and_listing():
    data = xlsx_bytes({"表紙": [["売上報告"]], "11月": [HEADER] + ROWS[:3], "12月": [HEADER] + ROWS[3:]})
    sheets, issue = list_sheets("a.xlsx", data)
    assert issue is None
    assert sheets == ["表紙", "11月", "12月"]
    assert len(ok_table("a.xlsx", data, sheet="12月").rows) == 2
    assert error_messages("a.xlsx", data, sheet="1月") == ["a.xlsx：シート「1月」が見つかりません。"]


def test_excel_hidden_sheet_is_listed_last_and_not_default():
    import openpyxl

    wb = openpyxl.Workbook()
    hidden = wb.active
    hidden.title = "作業用"
    hidden.append(["x"])
    hidden.sheet_state = "hidden"
    ws = wb.create_sheet("売上")
    for r in [HEADER] + ROWS:
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    data = buf.getvalue()
    assert list_sheets("a.xlsx", data)[0] == ["売上", "作業用"]
    assert ok_table("a.xlsx", data).sheet == "売上"


def test_excel_title_rows_above_header():
    data = xlsx_bytes({"S": [["売上明細"], [], HEADER] + ROWS})
    table = ok_table("a.xlsx", data, header_row=3)
    assert table.header == HEADER
    assert table.line_numbers[0] == 4


def test_excel_float_values():
    data = xlsx_bytes({"S": [HEADER, ["2026-11-01", "A", 2.0, 1.5]]})
    assert ok_table("a.xlsx", data).rows[0][2:] == ["2", "1.5"]


def test_excel_datetime_with_time_keeps_time():
    from datetime import datetime

    data = xlsx_bytes({"S": [HEADER, [datetime(2026, 11, 1, 10, 30), "A", 1, 1]]})
    assert ok_table("a.xlsx", data).rows[0][0] == "2026-11-01 10:30:00"


def test_excel_formula_cells_are_not_executed():
    """数式セルは実行せず、保存されている値（openpyxlで作ったファイルでは空）を読む。"""
    data = xlsx_bytes({"S": [HEADER, ["2026-11-01", '=HYPERLINK("http://example.com","x")', 1, "=1+1"]]})
    row = ok_table("a.xlsx", data).rows[0]
    assert row[1] == "" and row[3] == ""


def test_excel_values_outside_header_are_warned():
    data = xlsx_bytes({"S": [HEADER, ["2026-11-01", "A", 1, 1, None, "メモ"]]})
    result = read_file("a.xlsx", data)
    assert result.ok
    assert "見出しのない列に値がある行" in result.issues[0].message


def test_excel_empty_sheet():
    data = xlsx_bytes({"S": []})
    assert error_messages("a.xlsx", data) == ["a.xlsx［S］：データがありません（シートが空です）。"]


@pytest.mark.parametrize(
    "data, expected",
    [
        (b"not an excel file", "Excel（.xlsx）ファイルとして読み込めません"),
        (b"PK\x03\x04broken", "Excelファイルが破損しています"),
        (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 100, "パスワード付き、または旧形式"),
    ],
    ids=["Excelでない", "壊れたZIP", "旧形式・パスワード付き"],
)
def test_excel_broken_files(data, expected):
    assert expected in error_messages("a.xlsx", data)[0]


def zip_with(entries: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in entries.items():
            zf.writestr(name, content)
    return buf.getvalue()


def test_excel_zip_bomb_is_rejected():
    bomb = zip_with({"xl/workbook.xml": b"<x/>", "xl/big.xml": b"0" * (20 * 1024 * 1024)})
    assert "展開後のサイズが大きすぎる" in error_messages("bomb.xlsx", bomb)[0]


def test_excel_with_macro_is_rejected():
    data = zip_with({"xl/workbook.xml": b"<x/>", "xl/vbaProject.bin": b"macro"})
    assert "マクロ" in error_messages("a.xlsx", data)[0]


def test_zip_without_workbook_is_rejected():
    data = zip_with({"word/document.xml": b"<x/>"})
    assert "Excelブックとして必要な情報" in error_messages("a.xlsx", data)[0]


@pytest.mark.parametrize(
    "name, expected",
    [("a.xls", "旧形式のExcel"), ("a.xlsm", "マクロ付き"), ("a.txt", "対応していないファイル形式"), ("a", "対応していないファイル形式")],
)
def test_unsupported_extensions(name, expected):
    assert expected in error_messages(name, b"data")[0]


def test_extension_is_case_insensitive():
    assert ok_table("A.CSV", sample_csv()).header == HEADER
    assert ok_table("A.XLSX", sample_xlsx()).header == HEADER


def test_excel_xxe_is_rejected():
    """外部実体参照（XXE）を含むExcelは、外部ファイルを読まずに拒否されること（defusedxml）。"""
    data = sample_xlsx()
    src = zipfile.ZipFile(io.BytesIO(data))
    entries = {n: src.read(n) for n in src.namelist()}
    entries["xl/worksheets/sheet1.xml"] = (
        b'<?xml version="1.0"?><!DOCTYPE x [<!ENTITY xxe SYSTEM "file:///etc/hostname">]>'
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
        b'<row r="1"><c r="A1" t="inlineStr"><is><t>&xxe;</t></is></c></row></sheetData></worksheet>'
    )
    result = read_file("xxe.xlsx", zip_with(entries))
    assert result.table is None
    assert result.issues[0].is_error


def test_excel_broken_sheet_xml_is_reported():
    src = zipfile.ZipFile(io.BytesIO(sample_xlsx()))
    entries = {n: src.read(n) for n in src.namelist()}
    entries["xl/worksheets/sheet1.xml"] = b"<worksheet><sheetData><row><c>"  # 途中で切れたXML
    result = read_file("broken.xlsx", zip_with(entries))
    assert result.table is None
    assert result.issues[0].is_error


def test_csv_reader_handles_shift_jis_special_chars():
    data = csv_bytes(HEADER, [["2026-11-01", "①髙﨑ソース", 1, 100]], encoding="cp932")
    assert ok_table("a.csv", data).rows[0][1] == "①髙﨑ソース"
