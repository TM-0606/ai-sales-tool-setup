"""安全性のテスト：外部送信しないこと、Excel出力の数式インジェクション対策。"""

import io
import socket
import tomllib
from pathlib import Path

import openpyxl
import pytest

from sales import load_files, monthly_sales, summarize, to_excel

ROOT = Path(__file__).resolve().parent.parent
HEADER = "日付,商品名,数量,単価\n"

DANGEROUS_NAMES = [
    "=1+1",
    '=HYPERLINK("http://example.com","クリック")',
    "=cmd|' /C calc'!A0",
    "+1+1",
    "-1+1",
    "@SUM(1,1)",
    "\t=1+1",
    "＝1+1",
]


def load(content: str, name: str = "sales.csv"):
    result = load_files([(name, content.encode())])
    assert result.ok, result.errors
    return result.details


def open_workbook(details):
    return openpyxl.load_workbook(io.BytesIO(to_excel(details)))


# ---- 外部送信しないこと ------------------------------------------------


def test_processing_does_not_use_network(monkeypatch):
    """読み込み・集計・Excel出力の間、通信を一切禁止しても動くこと。"""

    def blocked(*args, **kwargs):
        raise AssertionError("ネットワーク通信が発生しました")

    monkeypatch.setattr(socket, "socket", blocked)
    monkeypatch.setattr(socket, "create_connection", blocked)
    monkeypatch.setattr(socket, "getaddrinfo", blocked)

    details = load(HEADER + "2026-11-01,商品A,2,1000\n")
    summarize(details)
    monthly_sales(details)
    assert to_excel(details)


def test_streamlit_config_keeps_data_local():
    config = tomllib.loads((ROOT / ".streamlit" / "config.toml").read_text(encoding="utf-8"))
    assert config["browser"]["gatherUsageStats"] is False  # 利用状況データを送らない
    assert config["server"]["address"] == "localhost"  # 自分のPCからのみアクセス可能
    assert config["server"]["enableXsrfProtection"] is True
    assert config["server"]["maxUploadSize"] <= 50
    assert config["client"]["toolbarMode"] == "minimal"  # Deployボタンを隠す


def test_source_code_has_no_network_libraries():
    """アプリのコードが通信用ライブラリを使っていないこと。"""
    forbidden = ["requests", "urllib", "http.client", "httpx", "aiohttp", "socket", "smtplib", "ftplib"]
    for path in [ROOT / "app.py", ROOT / "sales.py"]:
        source = path.read_text(encoding="utf-8")
        for lib in forbidden:
            assert f"import {lib}" not in source, f"{path.name} が {lib} を使っています"
            assert f"from {lib}" not in source, f"{path.name} が {lib} を使っています"


# ---- Excel数式インジェクション対策 -------------------------------------


@pytest.mark.parametrize("name", DANGEROUS_NAMES)
def test_excel_product_name_is_never_a_formula(name):
    quoted = '"' + name.replace('"', '""') + '"'
    details = load(HEADER + f"2026-11-01,{quoted},1,100\n")
    cell = open_workbook(details)["明細"]["C2"]
    assert cell.data_type == "s", "文字列ではなく数式として保存されている"
    assert cell.value == name.strip(), "表示される値が変わってはいけない"
    assert cell.quotePrefix is True, "文字列として扱う印が付いていない"


def test_excel_file_name_is_never_a_formula():
    details = load(HEADER + "2026-11-01,商品A,1,100\n", name="=1+1.csv")
    cell = open_workbook(details)["明細"]["A2"]
    assert cell.data_type == "s"
    assert cell.value == "=1+1.csv"


def test_excel_contains_no_formulas_at_all():
    rows = "".join(f'2026-11-0{i + 1},"{n.replace(chr(34), chr(34) * 2)}",1,100\n' for i, n in enumerate(DANGEROUS_NAMES))
    workbook = open_workbook(load(HEADER + rows))
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                assert cell.data_type != "f", f"{sheet.title}!{cell.coordinate} が数式になっている"


def test_excel_normal_text_has_no_quote_prefix():
    cell = open_workbook(load(HEADER + "2026-11-01,商品A,1,100\n"))["明細"]["C2"]
    assert cell.value == "商品A"
    assert cell.quotePrefix is False
