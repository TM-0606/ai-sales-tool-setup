"""v2 の安全性テスト：外部送信しないこと、秘密情報を含まないこと、出力の安全性。"""

import io
import re
import socket
import subprocess
import sys
from datetime import date
from pathlib import Path

import openpyxl
from helpers import HEADER, ROWS, csv_bytes, xlsx_bytes

from salesapp.ai_insights import local_insights
from salesapp.pipeline import load_dataset
from salesapp.reports import prepare_report, to_excel_report, to_pdf_report

ROOT = Path(__file__).resolve().parent.parent
NETWORK_LIBS = ["requests", "urllib", "http.client", "httpx", "httpx2", "aiohttp", "socket", "smtplib", "ftplib", "anthropic"]


def test_full_v2_pipeline_works_without_network(monkeypatch):
    """読込（CSV・Excel）→検証→集計→Excel/PDF出力→自動所見が、通信を禁止しても完了すること。"""

    def blocked(*args, **kwargs):
        raise AssertionError("ネットワーク通信が発生しました")

    monkeypatch.setattr(socket, "socket", blocked)
    monkeypatch.setattr(socket, "create_connection", blocked)
    monkeypatch.setattr(socket, "getaddrinfo", blocked)

    files = [("a.csv", csv_bytes(HEADER, ROWS[:3], "cp932")), ("b.xlsx", xlsx_bytes({"S": [HEADER] + ROWS[3:]}))]
    ds = load_dataset(files)
    assert ds.ok
    report = prepare_report(ds.details, date(2026, 11, 1), date(2026, 12, 31), optional_fields=ds.optional_fields)
    assert to_excel_report(report) and to_pdf_report(report)
    assert local_insights(report)


def test_core_modules_do_not_import_network_libraries():
    """AI機能（ai_insights）以外のコードは通信用ライブラリを使わない。ai_insights も読み込み時には使わない。"""
    paths = [ROOT / "streamlit_app.py", *sorted((ROOT / "salesapp").glob("*.py"))]
    for path in paths:
        source = path.read_text(encoding="utf-8")
        top_level = [line for line in source.splitlines() if line.startswith(("import ", "from "))]
        for lib in NETWORK_LIBS:
            for line in top_level:
                assert not re.match(rf"(import|from) {re.escape(lib)}(\s|\.|$)", line), f"{path.name}: {line}"
        if path.name != "ai_insights.py":
            assert "anthropic" not in "\n".join(line for line in source.splitlines() if "import" in line), path.name


def test_importing_the_app_modules_does_not_load_ai_sdk():
    code = (
        "import sys, salesapp.pipeline, salesapp.reports, salesapp.ai_insights, salesapp.charts;"
        "print('anthropic' in sys.modules)"
    )
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, cwd=ROOT, check=True)
    assert out.stdout.strip() == "False"


SECRET_PATTERNS = [
    r"sk-ant-[A-Za-z0-9_\-]{10,}",
    r"AKIA[0-9A-Z]{16}",
    r"ghp_[A-Za-z0-9]{30,}",
    r"-----BEGIN [A-Z ]*PRIVATE KEY-----",
    r"xox[baprs]-[A-Za-z0-9-]{10,}",
]


def test_repository_contains_no_secrets():
    tracked = subprocess.run(["git", "ls-files"], capture_output=True, text=True, cwd=ROOT).stdout.splitlines()
    if not tracked:  # Git の管理外で実行した場合はフォルダー内のテキストファイルを調べる
        tracked = [str(p.relative_to(ROOT)) for p in ROOT.rglob("*") if p.is_file() and ".venv" not in p.parts and ".git" not in p.parts]
    for name in tracked:
        path = ROOT / name
        if path.suffix.lower() in {".ttf", ".xlsx", ".jpg", ".png", ".pdf"} or not path.is_file():
            continue
        text = path.read_bytes().decode("utf-8", errors="ignore")
        for pattern in SECRET_PATTERNS:
            assert not re.search(pattern, text), f"{name} に秘密情報らしき文字列があります（{pattern}）"


def test_gitignore_protects_real_data_and_secrets():
    rules = (ROOT / ".gitignore").read_text(encoding="utf-8").splitlines()
    for rule in ["*.csv", "*.xlsx", ".env", ".streamlit/secrets.toml"]:
        assert rule in rules
    out = subprocess.run(["git", "check-ignore", "顧客データ.xlsx", "data/売上.csv", ".env"], capture_output=True, text=True, cwd=ROOT)
    if out.returncode in (0, 1) and out.stdout:
        assert len(out.stdout.splitlines()) == 3


def test_v2_excel_output_has_no_formulas_from_any_text_field():
    header = HEADER + ["店舗", "注文ID", "カテゴリ"]
    rows = [["2026-11-01", "=1+1", 1, 100, "=HYPERLINK(\"http://example.com\")", "@SUM(1)", "+cmd"]]
    ds = load_dataset([("=evil.csv", csv_bytes(header, rows))])
    assert ds.ok
    report = prepare_report(ds.details, date(2026, 11, 1), date(2026, 11, 30), optional_fields=ds.optional_fields, source_files=["=evil.csv"])
    wb = openpyxl.load_workbook(io.BytesIO(to_excel_report(report)))
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                assert cell.data_type != "f", f"{ws.title}!{cell.coordinate}"
