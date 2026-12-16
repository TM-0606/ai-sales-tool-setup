"""画面（app.py）のテスト。Streamlit の AppTest で、ブラウザを使わずに画面の中身を確認する。

ファイルアップロード欄はテストから操作できないため、st.file_uploader を
「指定したファイルを返す関数」に差し替えて実行する。
"""

from pathlib import Path

import pytest
import streamlit as st
from streamlit.testing.v1 import AppTest

APP = str(Path(__file__).resolve().parent.parent / "app.py")
HEADER = "日付,商品名,数量,単価\n"
SAMPLE = (
    HEADER
    + "2026-11-01,商品A,2,1000\n2026-11-02,商品B,3,2000\n2026-11-15,商品A,1,1000\n"
    + "2026-12-01,商品C,5,500\n2026-12-03,商品B,2,2000\n"
)


class FakeUpload:
    def __init__(self, name: str, data: bytes):
        self.name = name
        self._data = data

    def getvalue(self) -> bytes:
        return self._data


def run_app(monkeypatch, files) -> AppTest:
    uploads = [FakeUpload(name, data) for name, data in files]
    monkeypatch.setattr(st, "file_uploader", lambda *a, **k: uploads)
    at = AppTest.from_file(APP, default_timeout=30)
    at.run()
    assert not at.exception, at.exception
    return at


def test_no_file_shows_guidance(monkeypatch):
    at = run_app(monkeypatch, [])
    assert "CSVをアップロードすると" in at.info[0].value
    assert len(at.metric) == 0


def test_valid_files_show_expected_results(monkeypatch):
    at = run_app(monkeypatch, [("sales.csv", SAMPLE.encode())])
    metrics = {m.label: m.value for m in at.metric}
    assert metrics == {"売上合計": "15,500 円", "販売数量": "13", "明細件数": "5"}

    monthly = at.dataframe[0].value
    assert monthly["年月"].tolist() == ["2026-11", "2026-12"]
    assert monthly["売上金額"].tolist() == [9000, 6500]
    assert len(at.dataframe[1].value) == 5  # 明細一覧
    assert len(at.error) == 0
    # 月別売上は棒グラフ（標準表示）と円グラフの2タブ
    assert [t.label for t in at.tabs] == ["棒グラフ（月ごとの比較）", "円グラフ（構成比）"]
    assert len(at.get("vega_lite_chart")) == 2
    assert len(at.get("download_button")) == 1


@pytest.mark.parametrize(
    "files",
    [
        [("bad.csv", (HEADER + "2026-11-01,商品A,-1,1000\n").encode())],
        [("sjis.csv", SAMPLE.encode("cp932"))],
        [("empty.csv", b"")],
        [("ok.csv", SAMPLE.encode()), ("bad.csv", (HEADER + "2026/11/01,商品A,1,1\n").encode())],
    ],
    ids=["負数", "文字コード違い", "空ファイル", "複数ファイルの一部が不正"],
)
def test_errors_hide_all_results(monkeypatch, files):
    """エラー時は、集計値・グラフ・表・ダウンロードボタンを一切表示しない。"""
    at = run_app(monkeypatch, files)
    assert "集計を中止しました" in at.error[0].value
    assert len(at.metric) == 0
    assert len(at.get("vega_lite_chart")) == 0
    assert len(at.get("download_button")) == 0
    # 表示されている表はエラー一覧だけ
    assert len(at.dataframe) == 1
    assert at.dataframe[0].value.columns.tolist() == ["エラー内容"]


def test_error_values_are_not_rendered_as_markdown(monkeypatch):
    """CSVに書かれたリンク記法などが、画面上でリンクとして動かないこと。"""
    evil = "[ここをクリック](http://example.com)"
    at = run_app(monkeypatch, [("a.csv", (HEADER + f"{evil},商品A,1,1\n").encode())])
    # エラー文は Markdown を解釈する部品ではなく、表のセル（ただの文字）として表示される
    assert all("example.com" not in e.value for e in at.error)
    assert all("example.com" not in m.value for m in at.markdown)
    assert evil in at.dataframe[0].value["エラー内容"][0]


def test_more_than_100_errors_are_truncated(monkeypatch):
    rows = "".join(f"2026-11-01,商品,{-i - 1},1\n" for i in range(120))
    at = run_app(monkeypatch, [("many.csv", (HEADER + rows).encode())])
    assert "120 件" in at.error[0].value
    assert len(at.dataframe[0].value) == 100
    assert "ほか 20 件" in at.warning[0].value
