"""AI分析（salesapp.ai_insights）のテスト。実際のAPIには接続せず、偽のクライアントで確認する。"""

import json
from datetime import date
from pathlib import Path
from types import SimpleNamespace

import pytest

from helpers import HEADER, ROWS, csv_bytes, sample_csv
from streamlit.testing.v1 import AppTest

from salesapp import ai_insights
from salesapp.ai_insights import DEFAULT_MODEL, ai_status, build_ai_payload, generate_ai_comment, local_insights, payload_text
from salesapp.pipeline import load_dataset
from salesapp.reports import prepare_report

# 次のテストは anthropic ライブラリ（requirements-ai.txt）が必要。CI では常にインストールして実行する
needs_sdk = pytest.mark.skipif(
    __import__("importlib").util.find_spec("anthropic") is None, reason="anthropic 未インストール（pip install -r requirements-ai.txt）"
)

APP = str(Path(__file__).resolve().parent.parent / "streamlit_app.py")


def report_of(rows=ROWS, header=HEADER, start=date(2026, 11, 1), end=date(2026, 12, 3)):
    ds = load_dataset([("社外秘_売上.csv", csv_bytes(header, rows))])
    assert ds.ok
    return prepare_report(ds.details, start, end, optional_fields=ds.optional_fields, source_files=["社外秘_売上.csv"])


class FakeClient:
    def __init__(self, text="【売上の増減の要約】\n・テスト", stop_reason="end_turn"):
        self.calls = []
        self.response = SimpleNamespace(
            stop_reason=stop_reason, model=DEFAULT_MODEL, content=[SimpleNamespace(type="text", text=text)] if text else []
        )
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))

    def _create(self, **kwargs):
        self.calls.append(kwargs)
        return self.response


# ---- 有効・無効の判定 --------------------------------------------------------------------


def test_ai_disabled_by_default():
    status = ai_status({})
    assert not status.enabled
    assert "SALES_AI_ENABLED" in status.reason


def test_ai_requires_api_key():
    assert not ai_status({"SALES_AI_ENABLED": "1"}).enabled


@needs_sdk
def test_ai_enabled_with_flag_and_key():
    status = ai_status({"SALES_AI_ENABLED": "1", "ANTHROPIC_API_KEY": "dummy"})
    assert status.enabled and status.model == DEFAULT_MODEL
    assert ai_status({"SALES_AI_ENABLED": "1", "ANTHROPIC_API_KEY": "x", "SALES_AI_MODEL": "claude-sonnet-5-5"}).model == "claude-sonnet-5-5"


# ---- 送信内容 ----------------------------------------------------------------------------


def test_payload_contains_only_aggregates():
    payload = build_ai_payload(report_of())
    text = payload_text(payload)
    assert payload["集計値"]["総売上_円"] == 15500
    assert [m["売上金額_円"] for m in payload["月別売上"]] == [9000, 6500]
    assert "社外秘_売上.csv" not in text, "ファイル名を送ってはいけない"
    assert "2026-11-15" not in text, "明細（個々の取引）を送ってはいけない"
    assert "注文件数" not in payload["集計値"]
    json.loads(text)


def test_payload_masks_names():
    rows = [r + [s] for r, s in zip(ROWS, ["本店", "駅前店", "本店", "駅前店", "本店"])]
    text = payload_text(build_ai_payload(report_of(rows, HEADER + ["店舗"]), mask_names=True))
    for secret in ["商品A", "商品B", "商品C", "本店", "駅前店"]:
        assert secret not in text
    assert "商品1" in text and "店舗A" in text and "店舗B" in text


def test_payload_without_mask_keeps_names():
    assert "商品B" in payload_text(build_ai_payload(report_of(), mask_names=False))


# ---- 送信処理 ----------------------------------------------------------------------------


def test_no_consent_means_no_request():
    client = FakeClient()
    result = generate_ai_comment({"x": 1}, consent=False, client=client)
    assert client.calls == []
    assert result.text is None and "同意" in result.error


@needs_sdk
def test_request_contents():
    client = FakeClient()
    payload = build_ai_payload(report_of())
    result = generate_ai_comment(payload, consent=True, client=client)
    assert result.text.startswith("【売上の増減の要約】")
    call = client.calls[0]
    assert call["model"] == DEFAULT_MODEL
    assert "「原因」は断定しない" in call["system"]
    assert call["fallbacks"] == "default"
    assert call["output_config"] == {"effort": "medium"}
    assert payload_text(payload) in call["messages"][0]["content"], "画面で確認した内容と同じものを送る"


@needs_sdk
def test_refusal_is_handled():
    result = generate_ai_comment({"x": 1}, consent=True, client=FakeClient(stop_reason="refusal"))
    assert result.text is None and "応答を控えました" in result.error


@needs_sdk
def test_empty_answer_is_handled():
    result = generate_ai_comment({"x": 1}, consent=True, client=FakeClient(text=""))
    assert result.text is None


@needs_sdk
def test_truncated_answer_is_marked():
    result = generate_ai_comment({"x": 1}, consent=True, client=FakeClient(stop_reason="max_tokens"))
    assert "途中で終了" in result.text


# ---- 自動所見 ----------------------------------------------------------------------------


def test_local_insights_are_factual():
    lines = local_insights(report_of())
    text = "\n".join(lines)
    assert "総売上は 15,500 円" in text
    assert "「商品B」（10,000 円、構成比 64.5%）" in text
    assert "原因" not in text


def test_local_insights_skip_partial_months_and_flag_changes():
    rows = [["2026-01-01", "A", 1, 100], ["2026-01-31", "A", 1, 100], ["2026-02-01", "A", 1, 300], ["2026-02-28", "A", 1, 0], ["2026-03-05", "A", 1, 999]]
    text = "\n".join(local_insights(report_of(rows, start=date(2026, 1, 1), end=date(2026, 3, 5))))
    assert "直近の完全な月（2026-02）" in text
    assert "前月比が ±20% 以上動いた月：2026-02（+50.0%）" in text
    assert "2026-03（月の途中まで）" in text


def test_local_insights_empty():
    assert local_insights(report_of(start=date(2030, 1, 1), end=date(2030, 1, 2))) == ["対象期間にデータがありません。"]


# ---- 画面 --------------------------------------------------------------------------------


def run_ai_page(monkeypatch, env):
    for k in ["SALES_AI_ENABLED", "ANTHROPIC_API_KEY", "SALES_AI_MODEL"]:
        monkeypatch.delenv(k, raising=False)
    for k, v in env.items():
        monkeypatch.setenv(k, v)
    at = AppTest.from_file(APP, default_timeout=60)
    at.session_state["files"] = [("a.csv", sample_csv())]
    at.session_state["page"] = "AI分析（任意）"
    at.run()
    assert not at.exception
    return at


def test_ai_page_default_is_local_only(monkeypatch):
    calls = []
    monkeypatch.setattr(ai_insights, "generate_ai_comment", lambda *a, **k: calls.append(1))
    at = run_ai_page(monkeypatch, {})
    assert "AI機能は無効です" in at.info[0].value
    assert any("15,500" in m.value for m in at.markdown)  # 自動所見は表示される
    assert len(at.checkbox) == 0 and calls == []


@needs_sdk
def test_ai_page_requires_consent_before_sending(monkeypatch):
    calls = []

    def fake(payload, *, consent, **kwargs):
        calls.append((payload, consent))
        return ai_insights.AiResult("【売上の増減の要約】\n・テスト結果", None, DEFAULT_MODEL)

    monkeypatch.setattr(ai_insights, "generate_ai_comment", fake)
    at = run_ai_page(monkeypatch, {"SALES_AI_ENABLED": "1", "ANTHROPIC_API_KEY": "dummy-for-test"})
    button = next(b for b in at.button if b.label == "AIコメントを作成する")
    assert button.disabled, "同意するまで送信ボタンは押せない"
    assert calls == []
    at.checkbox(key="ai_consent").check().run()
    next(b for b in at.button if b.label == "AIコメントを作成する").click().run()
    assert len(calls) == 1 and calls[0][1] is True
    assert "商品B" not in payload_text(calls[0][0]), "既定では商品名を伏せて送る"
    assert any("テスト結果" in m.value for m in at.markdown)
