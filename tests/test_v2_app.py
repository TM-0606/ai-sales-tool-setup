"""v2 画面（streamlit_app.py）のテスト。Streamlit の AppTest でブラウザを使わずに確認する。

ファイルアップロード欄はテストから操作できないため、読み込み済みファイルを session_state に入れて実行する
（画面の「サンプルデータで試す」ボタンと同じ状態）。
"""

from datetime import date
from pathlib import Path

import pytest
from helpers import HEADER, ROWS, csv_bytes, sample_csv, xlsx_bytes
from streamlit.testing.v1 import AppTest

ROOT = Path(__file__).resolve().parent.parent
APP = str(ROOT / "streamlit_app.py")
SAMPLES = ROOT / "sample_data" / "v2"


def sample_files():
    return [(p.name, p.read_bytes()) for p in sorted(SAMPLES.iterdir()) if "エラー" not in p.name]


def run(files=None, page="ダッシュボード", **state) -> AppTest:
    at = AppTest.from_file(APP, default_timeout=60)
    if files is not None:
        at.session_state["files"] = files
    at.session_state["page"] = page
    for k, v in state.items():
        at.session_state[k] = v
    at.run()
    assert not at.exception, at.exception
    return at


def metrics(at) -> dict[str, str]:
    return {m.label: m.value for m in at.metric}


def test_start_screen_guides_user():
    at = run(page="データ取込")
    assert "サンプルデータで試してください" in at.info[0].value
    assert [b.label for b in at.button][:2] == ["サンプルデータで試す", "エラー確認用サンプルを読み込む"]


def test_sample_button_loads_demo_and_opens_dashboard():
    at = run(page="データ取込")
    at.button[0].click().run()
    assert not at.exception
    assert at.session_state["page"] == "ダッシュボード"
    assert len(at.session_state["files"]) == 3
    assert metrics(at)["総売上"].endswith("円")


def test_dashboard_kpis_match_v1_numbers():
    at = run([("a.csv", sample_csv())])
    assert metrics(at) == {"総売上": "15,500 円", "売上明細件数": "5 件", "販売数量": "13", "平均明細金額": "3,100 円"}
    assert [t.label for t in at.tabs] == ["月別推移", "商品別ランキング", "店舗別比較", "明細データ"]
    assert "店舗の列がないため" in at.info[0].value  # 店舗別比較は機能を制限して案内する


def test_dashboard_with_store_and_order_id():
    at = run(sample_files())
    m = metrics(at)
    assert set(m) == {"総売上", "売上明細件数", "販売数量", "平均明細金額", "注文件数", "平均注文額"}
    assert len(at.get("vega_lite_chart")) >= 3


def test_mixed_csv_excel_dashboard():
    files = [("11月.csv", csv_bytes(HEADER, ROWS[:3])), ("12月.xlsx", xlsx_bytes({"S": [HEADER] + ROWS[3:]}))]
    assert metrics(run(files))["総売上"] == "15,500 円"


def test_errors_hide_dashboard_and_reports():
    bad = [("bad.csv", csv_bytes(HEADER, [["2026-13-01", "A", "-1", "1"]]))]
    for page in ["ダッシュボード", "レポート出力"]:
        at = run(bad, page=page)
        assert "エラーが 2 件ある" in at.error[0].value
        assert len(at.metric) == 0
        assert len(at.get("download_button")) == 0
        assert len(at.get("vega_lite_chart")) == 0


def test_quality_page_lists_errors_with_location():
    at = run([("bad.csv", csv_bytes(HEADER, [["2026-13-01", "A", "1", "1"]]))], page="データ品質")
    table = at.dataframe[0].value
    assert table.columns.tolist() == ["区分", "ファイル名", "シート", "行番号", "列", "内容"]
    row = table.iloc[0]
    assert (row["区分"], row["ファイル名"], row["行番号"], row["列"]) == ("エラー", "bad.csv", "2", "日付")


def test_quality_page_error_sample():
    at = run([(n, d) for n, d in [(p.name, p.read_bytes()) for p in SAMPLES.iterdir()] if "エラー" in n], page="データ品質")
    assert metrics(at)["エラー"] == "6 件"


def test_duplicate_file_is_reported_on_quality_page():
    data = sample_csv()
    at = run([("a.csv", data), ("b.csv", data)], page="データ品質")
    assert "内容がまったく同じ" in at.dataframe[0].value["内容"].iloc[0]


def test_error_text_is_not_rendered_as_markdown():
    evil = "[クリック](http://example.com)"
    at = run([("a.csv", csv_bytes(HEADER, [[evil, "A", "1", "1"]]))], page="データ品質")
    for el in list(at.markdown) + list(at.error) + list(at.warning) + list(at.caption):
        assert "example.com" not in el.value or "\\" in el.value
    assert evil in at.dataframe[0].value["内容"].iloc[0]


def test_mapping_page_shows_suggestions_and_detects_problems():
    header = ["売上日", "品名", "販売数", "販売単価"]
    files = [("x.csv", csv_bytes(header, [["2026-11-01", "A", "1", "100"]]))]
    at = run(files, page="列名マッピング")
    values = {s.label: s.value for s in at.selectbox}
    assert values["日付（必須）"] == "売上日"
    assert values["単価（必須）"] == "販売単価"
    assert values["店舗（任意）"] == "（選択しない）"
    # 単価を数量と同じ列にすると重複としてエラーになる
    next(s for s in at.selectbox if s.label == "単価（必須）").set_value("販売数").run()
    assert any("複数の項目" in e.value for e in at.error)


def test_mapping_change_updates_dashboard():
    header = HEADER + ["定価"]
    files = [("x.csv", csv_bytes(header, [r + [9999] for r in ROWS]))]
    at = run(files, page="列名マッピング")
    next(s for s in at.selectbox if s.label == "単価（必須）").set_value("定価").run()
    at.session_state["page"] = "ダッシュボード"
    at.run()
    assert metrics(at)["総売上"] == f"{13 * 9999:,} 円"


def test_import_page_lists_files_with_sheet_selector():
    data = xlsx_bytes({"表紙": [["報告書"]], "明細": [HEADER] + ROWS})
    at = run([("x.xlsx", data)], page="データ取込")
    sheet = next(s for s in at.selectbox if s.label == "シート")
    assert sheet.options == ["表紙", "明細"]
    sheet.set_value("明細").run()
    at.session_state["page"] = "ダッシュボード"
    at.run()
    assert metrics(at)["総売上"] == "15,500 円"


def test_csv_encoding_selector():
    at = run([("s.csv", sample_csv(encoding="cp932"))], page="データ取込")
    enc = next(s for s in at.selectbox if s.label == "文字コード")
    enc.set_value("utf-8").run()
    at.session_state["page"] = "データ品質"
    at.run()
    assert "文字コード「UTF-8」として読み込めません" in at.dataframe[0].value["内容"].iloc[0]


def test_remove_file_button():
    at = run([("a.csv", sample_csv()), ("b.csv", csv_bytes(HEADER, ROWS[:1]))], page="データ取込")
    next(b for b in at.button if b.label == "外す").click().run()
    assert [n for n, _ in at.session_state["files"]] == ["b.csv"]


def test_period_filter_changes_kpis():
    at = run([("a.csv", sample_csv())])
    at.date_input(key="w_period").set_value((date(2026, 12, 1), date(2026, 12, 3))).run()
    assert metrics(at)["総売上"] == "6,500 円"


def test_period_preset():
    at = run([("a.csv", sample_csv())])
    at.selectbox(key="w_preset").set_value("最新月").run()
    assert metrics(at)["総売上"] == "6,500 円"


def test_filters_survive_page_navigation():
    """回帰テスト：フィルターを表示しないページを経由しても条件が保たれること。"""
    files = [("a.csv", csv_bytes(HEADER + ["店舗"], [r + [s] for r, s in zip(ROWS, ["本店", "駅前店", "本店", "駅前店", "本店"])]))]
    at = run(files)
    at.multiselect(key="w_stores").set_value(["駅前店"]).run()
    assert metrics(at)["総売上"] == "8,500 円"
    for page in ["データ取込", "ダッシュボード"]:
        at.session_state["page"] = page
        at.run()
        assert not at.exception
    assert metrics(at)["総売上"] == "8,500 円"


def test_no_store_selected_does_not_crash():
    """回帰テスト：店舗の選択をすべて外しても画面が落ちないこと。"""
    files = [("a.csv", csv_bytes(HEADER + ["店舗"], [r + ["本店"] for r in ROWS]))]
    at = run(files)
    at.multiselect(key="w_stores").set_value([]).run()
    assert not at.exception
    assert metrics(at)["総売上"] == "0 円"
    assert any("店舗を1つ以上" in w.value for w in at.warning)


def test_report_page_creates_downloads():
    at = run([("a.csv", sample_csv())], page="レポート出力")
    info = at.dataframe[0].value.set_index("項目")["内容"]
    assert info["総売上"] == "15,500 円"
    next(b for b in at.button if b.label == "レポートを作成する").click().run()
    assert not at.exception
    assert len(at.get("download_button")) == 2


@pytest.mark.parametrize("page", ["データ取込", "列名マッピング", "データ品質", "ダッシュボード", "レポート出力"])
def test_every_page_renders_without_files(page):
    run(page=page)


@pytest.mark.parametrize("page", ["データ取込", "列名マッピング", "データ品質", "ダッシュボード", "レポート出力"])
def test_every_page_renders_with_samples(page):
    run(sample_files(), page=page)
