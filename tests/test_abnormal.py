"""異常系テスト（ご依頼のチェックリストに1対1で対応）。

| チェック項目                     | テスト                                   |
|----------------------------------|------------------------------------------|
| 空のCSV                          | test_empty_csv_*                         |
| 必須列の不足                     | test_missing_required_columns_*          |
| 不正な日付                       | test_invalid_date_*                      |
| 数量・単価に文字列が混入         | test_text_in_numbers_*                   |
| 負数の入力                       | test_negative_numbers_*                  |
| 文字コードが異なるCSV            | test_other_encodings_*                   |
| 複数ファイルの一部に不正データ   | test_partially_invalid_multiple_files_*  |
"""

import pytest

from sales import load_files

HEADER = "日付,商品名,数量,単価\n"
GOOD = HEADER + "2026-11-01,商品A,2,1000\n2026-12-01,商品B,1,500\n"


def errors_of(*files: tuple[str, bytes]) -> list[str]:
    result = load_files(list(files))
    assert not result.ok, "不正データなのに集計が成功してしまった"
    assert result.details is None, "エラー時に集計用データが返ってはいけない"
    return result.errors


# ---- 空のCSV -----------------------------------------------------------


@pytest.mark.parametrize(
    "content",
    [b"", b"\n", b"\r\n\r\n", "   ".encode(), "﻿".encode("utf-8"), HEADER.encode(), (HEADER + ",,,\n").encode()],
    ids=["0バイト", "改行のみ", "CRLF改行のみ", "空白のみ", "BOMのみ", "見出しのみ", "見出し＋空の行"],
)
def test_empty_csv_is_rejected(content):
    assert errors_of(("empty.csv", content)) == ["empty.csv：データがありません。"]


# ---- 必須列の不足 ------------------------------------------------------


@pytest.mark.parametrize(
    "header, missing",
    [
        ("商品名,数量,単価", "日付"),
        ("日付,数量,単価", "商品名"),
        ("日付,商品名,単価", "数量"),
        ("日付,商品名,数量", "単価"),
        ("date,item,qty,price", "日付、商品名、数量、単価"),
    ],
)
def test_missing_required_columns_are_named(header, missing):
    content = f"{header}\n" + ",".join(["x"] * len(header.split(","))) + "\n"
    assert errors_of(("a.csv", content.encode())) == [f"a.csv：必須列がありません（{missing}）。"]


def test_missing_required_columns_similar_name_is_not_accepted():
    # 「日付 」（空白）は許容するが、「日 付」や「売上日」は別の列として扱う
    errors = errors_of(("a.csv", "売上日,商品名,数量,単価\n2026-11-01,A,1,1\n".encode()))
    assert errors == ["a.csv：必須列がありません（日付）。"]


# ---- 不正な日付 --------------------------------------------------------


@pytest.mark.parametrize(
    "value",
    [
        "2026/11/01",  # 区切りがスラッシュ
        "2026-1-5",  # ゼロ埋めなし
        "2026-02-29",  # うるう年ではない
        "2026-04-31",  # 存在しない日
        "2026-00-10",  # 0月
        "2026-11-01 10:00",  # 時刻付き
        "２０２６-１１-０１",  # 全角数字
        "令和8年11月1日",  # 和暦
        "",  # 空欄
    ],
)
def test_invalid_date_is_rejected(value):
    errors = errors_of(("a.csv", (HEADER + f"{value},商品A,1,100\n").encode()))
    assert errors == [
        f"a.csv 2行目：日付「{value}」が不正です。YYYY-MM-DD形式の実在する日付を入力してください。"
    ]


# ---- 数量・単価に文字列が混入 ------------------------------------------


@pytest.mark.parametrize("column", ["数量", "単価"])
@pytest.mark.parametrize("value", ["abc", "十", "1個", "100円", "1e3", "１０", "NaN", "null", " "])
def test_text_in_numbers_is_rejected(column, value):
    quantity, price = (value, "100") if column == "数量" else ("1", value)
    errors = errors_of(("a.csv", (HEADER + f"2026-11-01,商品A,{quantity},{price}\n").encode()))
    assert errors == [
        f"a.csv 2行目：{column}「{value.strip()}」が不正です。0以上の整数を入力してください。"
    ]


# ---- 負数の入力 --------------------------------------------------------


@pytest.mark.parametrize("column", ["数量", "単価"])
@pytest.mark.parametrize("value", ["-1", "-0", "-1000", "－1", "▲1", "(1)"])
def test_negative_numbers_are_rejected(column, value):
    quantity, price = (value, "100") if column == "数量" else ("1", value)
    errors = errors_of(("a.csv", (HEADER + f"2026-11-01,商品A,{quantity},{price}\n").encode()))
    assert errors == [f"a.csv 2行目：{column}「{value}」が不正です。0以上の整数を入力してください。"]


# ---- 文字コードが異なるCSV ---------------------------------------------


@pytest.mark.parametrize("encoding", ["cp932", "euc_jp", "utf-16", "utf-16-le", "utf-32"])
def test_other_encodings_are_rejected(encoding):
    errors = errors_of(("a.csv", GOOD.encode(encoding)))
    assert errors == ["a.csv：文字コードがUTF-8ではありません。UTF-8で保存し直してください。"]


def test_other_encodings_binary_file_is_rejected():
    xlsx_like = b"PK\x03\x04" + bytes(range(256))  # CSVではないファイル（Excel等）を誤って選んだ場合
    assert errors_of(("a.csv", xlsx_like)) == [
        "a.csv：文字コードがUTF-8ではありません。UTF-8で保存し直してください。"
    ]


# ---- 複数ファイルの一部に不正データ ------------------------------------


def test_partially_invalid_multiple_files_stop_everything():
    errors = errors_of(
        ("1_ok.csv", GOOD.encode()),
        ("2_bad.csv", (HEADER + "2026-11-01,商品A,-1,100\n").encode()),
        ("3_ok.csv", GOOD.encode()),
    )
    assert errors == ["2_bad.csv 2行目：数量「-1」が不正です。0以上の整数を入力してください。"]


def test_partially_invalid_multiple_files_reports_every_bad_file():
    errors = errors_of(
        ("ok.csv", GOOD.encode()),
        ("sjis.csv", GOOD.encode("cp932")),
        ("empty.csv", b""),
        ("nocol.csv", "日付,商品名\n2026-11-01,A\n".encode()),
        ("bad.csv", (HEADER + "2026/11/01,商品A,x,100\n").encode()),
    )
    assert errors == [
        "sjis.csv：文字コードがUTF-8ではありません。UTF-8で保存し直してください。",
        "empty.csv：データがありません。",
        "nocol.csv：必須列がありません（数量、単価）。",
        "bad.csv 2行目：日付「2026/11/01」が不正です。YYYY-MM-DD形式の実在する日付を入力してください。",
        "bad.csv 2行目：数量「x」が不正です。0以上の整数を入力してください。",
    ]


def test_partially_invalid_multiple_files_last_row_only():
    # 1000行のうち最後の1行だけが不正でも、集計は止まる
    rows = "".join(f"2026-11-{(i % 28) + 1:02d},商品{i},1,100\n" for i in range(999))
    content = HEADER + rows + "2026-11-30,最後,1,-100\n"
    errors = errors_of(("big.csv", content.encode()), ("ok.csv", GOOD.encode()))
    assert errors == ["big.csv 1001行目：単価「-100」が不正です。0以上の整数を入力してください。"]
