"""売上分析コメント：ルールベースの自動所見（ローカル）と、任意のAIコメント（Claude API）。

安全のための設計
- 既定では外部へ一切送信しない。AIコメントは次の3つがそろったときだけ実行する：
  1. 環境変数 SALES_AI_ENABLED=1（運用者が機能を有効化）
  2. APIキー（環境変数 ANTHROPIC_API_KEY）
  3. 画面で送信内容を確認し、利用者が同意のチェックを入れる
- 送信するのは集計値（月別売上・上位商品・店舗別など）だけ。明細・ファイル名は送らない。
  商品名・店舗名は「商品1」「店舗A」のように伏せて送ることもできる。
- AIにはデータにない事実や原因を断定しないよう指示し、画面でも「参考情報」と明示する。
- AIを使わない場合でも、数値から機械的に作る「自動所見」（local_insights）を表示する。
- anthropic ライブラリは AI を使うときだけ読み込む（基本機能はこのライブラリがなくても動く）。
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass

import pandas as pd

from .analytics import NOTE_NO_DATA, NOTE_PARTIAL_END, NOTE_PARTIAL_START, format_rate
from .mapping import STORE
from .reports import ReportData

ENV_ENABLED = "SALES_AI_ENABLED"
ENV_MODEL = "SALES_AI_MODEL"
ENV_API_KEY = "ANTHROPIC_API_KEY"
DEFAULT_MODEL = "claude-opus-5-5"
TOP_PRODUCTS_SENT = 10
LARGE_CHANGE = 0.2  # 前月比・前年同月比がこの割合以上動いた月を「注意」とする

SYSTEM_PROMPT = """あなたは中小企業の売上データを読み解くアシスタントです。
渡されるのは売上の「集計値」だけです（明細データ・社外の情報・天候・販促の実施状況などは含まれません）。

必ず守ること：
- 数値は渡されたデータにあるものだけを使う。計算した値を書く場合は元の数値から正確に計算する。
- データにない事実（競合、天候、キャンペーン、景気など）を事実として書かない。
- 売上が増減した「原因」は断定しない。原因の候補を挙げる場合は「〜の可能性があります（要確認：…）」の形で、確認方法を添える。
- 「注記」に「月の途中まで」「データなし」とある月は、比較の解釈に注意が必要であることを明記する。
- 商品名・店舗名が「商品1」「店舗A」のように伏せられている場合は、その表記のまま使う。
- Markdownの記法（#、*、リンク）は使わず、プレーンテキストで書く。

出力の形式（見出しはこのとおり、各項目は「・」で始まる箇条書き、全体で600字程度）：
【売上の増減の要約】
【売上上位商品について】
【注意すべき数値の変化】
【改善施策の候補（検証が必要な仮説）】
"""


# ---- 自動所見（ローカル、外部送信なし） -------------------------------------------------


def _complete_months(monthly: pd.DataFrame) -> pd.DataFrame:
    """比較に使える月（データがあり、月の途中でない月）。"""
    bad = monthly["注記"].str.contains(f"{NOTE_NO_DATA}|{NOTE_PARTIAL_START}|{NOTE_PARTIAL_END}", regex=True)
    return monthly[~bad]


def local_insights(report: ReportData) -> list[str]:
    """数値から機械的に作る所見。推測や原因の説明は含めない。"""
    k = report.kpis
    lines: list[str] = []
    if k.row_count == 0:
        return ["対象期間にデータがありません。"]

    total = f"対象期間（{report.period_label}）の総売上は {k.total_sales:,} 円、明細 {k.row_count:,} 件です。"
    if report.comparison.available:
        total += f"前年同期（{report.comparison.previous_sales:,} 円）と比べて {format_rate(report.comparison.change_rate)} です。"
    lines.append(total)

    months = _complete_months(report.monthly)
    if len(months):
        latest = months.iloc[-1]
        text = f"直近の完全な月（{latest['年月']}）の売上は {int(latest['売上金額']):,} 円"
        parts = []
        if pd.notna(latest["前月比"]):
            parts.append(f"前月比 {format_rate(latest['前月比'])}")
        if pd.notna(latest["前年同月比"]):
            parts.append(f"前年同月比 {format_rate(latest['前年同月比'])}")
        lines.append(text + (f"（{'、'.join(parts)}）。" if parts else "。"))
        if len(months) >= 2:
            best = months.loc[months["売上金額"].idxmax()]
            worst = months.loc[months["売上金額"].idxmin()]
            lines.append(
                f"期間内で売上が最も大きい月は {best['年月']}（{int(best['売上金額']):,} 円）、"
                f"最も小さい月は {worst['年月']}（{int(worst['売上金額']):,} 円）です。"
            )
        for col, label in (("前月比", "前月比"), ("前年同月比", "前年同月比")):
            big = months[months[col].abs() >= LARGE_CHANGE]
            if len(big):
                shown = "、".join(f"{r['年月']}（{format_rate(r[col])}）" for _, r in big.tail(5).iterrows())
                lines.append(f"{label}が ±{LARGE_CHANGE:.0%} 以上動いた月：{shown}。")

    products = report.products
    if len(products):
        top = products.iloc[0]
        top3 = products.head(3)["構成比"].sum()
        lines.append(
            f"売上1位の商品は「{top['商品名']}」（{int(top['売上金額']):,} 円、構成比 {top['構成比']:.1%}）。"
            f"上位3商品で売上の {top3:.1%} を占めます（全 {len(products):,} 商品）。"
        )
    if report.stores is not None and len(report.stores) > 1:
        s = report.stores.iloc[0]
        lines.append(f"店舗別では「{s[STORE]}」が最も大きく、構成比 {s['構成比']:.1%} です。")

    noted = report.monthly[report.monthly["注記"] != ""]
    if len(noted):
        lines.append("注記のある月：" + "、".join(f"{r['年月']}（{r['注記']}）" for _, r in noted.iterrows()) + "。比較の際は注意してください。")
    return lines


# ---- AIへ送る内容（集計値のみ） -------------------------------------------------------


def _alias(names: list[str], prefix: str, letters: bool = False) -> dict[str, str]:
    def label(i: int) -> str:
        if not letters:
            return f"{prefix}{i + 1}"
        s, n = "", i
        while True:
            s = chr(ord("A") + n % 26) + s
            n = n // 26 - 1
            if n < 0:
                return prefix + s

    return {name: label(i) for i, name in enumerate(names)}


def _num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NA:
        return None
    if isinstance(v, float):
        return round(v, 4)
    return int(v) if hasattr(v, "__int__") and not isinstance(v, str) else v


def build_ai_payload(report: ReportData, mask_names: bool = False) -> dict:
    """AIに送る内容。明細・ファイル名は含めない。利用者は送信前にこの内容をそのまま確認できる。"""
    product_names = report.products["商品名"].head(TOP_PRODUCTS_SENT).tolist()
    p_alias = _alias(product_names, "商品") if mask_names else {n: n for n in product_names}
    payload: dict = {
        "対象期間": report.period_label,
        "集計値": {
            "総売上_円": report.kpis.total_sales,
            "明細件数": report.kpis.row_count,
            "販売数量": report.kpis.total_quantity,
            "平均明細金額_円": _num(report.kpis.avg_line_amount),
        },
        "前年同期比": format_rate(report.comparison.change_rate) if report.comparison.available else "算出不可（前年同期間のデータなし）",
        "月別売上": [
            {
                "年月": r["年月"],
                "売上金額_円": int(r["売上金額"]),
                "前月比": format_rate(r["前月比"]),
                "前年同月比": format_rate(r["前年同月比"]),
                "注記": r["注記"],
            }
            for _, r in report.monthly.iterrows()
        ],
        f"売上上位{TOP_PRODUCTS_SENT}商品": [
            {"順位": int(r["順位"]), "商品名": p_alias[r["商品名"]], "売上金額_円": int(r["売上金額"]), "構成比": f"{r['構成比']:.1%}"}
            for _, r in report.products.head(TOP_PRODUCTS_SENT).iterrows()
        ],
        "商品数": len(report.products),
    }
    if report.kpis.order_count is not None:
        payload["集計値"]["注文件数"] = report.kpis.order_count
        payload["集計値"]["平均注文額_円"] = _num(report.kpis.avg_order_value)
    if report.stores is not None:
        store_names = report.stores[STORE].tolist()
        s_alias = _alias(store_names, "店舗", letters=True) if mask_names else {n: n for n in store_names}
        payload["店舗別"] = [
            {"店舗": s_alias[r[STORE]], "売上金額_円": int(r["売上金額"]), "構成比": f"{r['構成比']:.1%}"}
            for _, r in report.stores.iterrows()
        ]
    return payload


def payload_text(payload: dict) -> str:
    return json.dumps(payload, ensure_ascii=False, indent=2)


# ---- AIコメントの実行 ------------------------------------------------------------------


@dataclass(frozen=True)
class AiStatus:
    enabled: bool
    reason: str
    model: str


def ai_status(env: dict | None = None) -> AiStatus:
    """AI機能が使える状態か。既定（環境変数なし）では無効。"""
    env = os.environ if env is None else env
    model = env.get(ENV_MODEL) or DEFAULT_MODEL
    if env.get(ENV_ENABLED) != "1":
        return AiStatus(False, f"AI機能は無効です（有効にするには環境変数 {ENV_ENABLED}=1 を設定します）。", model)
    if not env.get(ENV_API_KEY):
        return AiStatus(False, f"APIキーが設定されていません（環境変数 {ENV_API_KEY}）。", model)
    try:
        import anthropic  # noqa: F401
    except ImportError:
        return AiStatus(False, "anthropic ライブラリが入っていません（pip install -r requirements-ai.txt）。", model)
    return AiStatus(True, "利用できます。", model)


@dataclass(frozen=True)
class AiResult:
    text: str | None
    error: str | None = None
    model: str | None = None


def generate_ai_comment(payload: dict, *, consent: bool, client=None, model: str | None = None) -> AiResult:
    """集計値をClaudeに送り、分析コメントを得る。consent=False なら何も送らない。"""
    if not consent:
        return AiResult(None, "送信内容への同意がないため、AIへの送信は行いませんでした。")
    try:
        import anthropic
    except ImportError:
        return AiResult(None, "anthropic ライブラリが入っていません（pip install -r requirements-ai.txt）。")

    model = model or os.environ.get(ENV_MODEL) or DEFAULT_MODEL
    client = client or anthropic.Anthropic()  # APIキーは環境変数から読む（コードに埋め込まない）
    try:
        response = client.beta.messages.create(
            model=model,
            max_tokens=16000,
            system=SYSTEM_PROMPT,
            output_config={"effort": "medium"},
            # 安全上の理由で応答が拒否された場合に、サーバー側で別モデルに切り替えて応答させる
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
            messages=[{"role": "user", "content": "次の売上集計データを分析してください。\n\n" + payload_text(payload)}],
        )
    except anthropic.AuthenticationError:
        return AiResult(None, "APIキーが無効です。設定を確認してください。")
    except anthropic.PermissionDeniedError:
        return AiResult(None, "このAPIキーには利用権限がありません。")
    except anthropic.RateLimitError:
        return AiResult(None, "利用上限に達しました。しばらく待ってから再度お試しください。")
    except anthropic.APIStatusError as exc:
        return AiResult(None, f"AIサービスでエラーが発生しました（ステータス {exc.status_code}）。")
    except anthropic.APIConnectionError:
        return AiResult(None, "AIサービスに接続できませんでした。ネットワークを確認してください。")

    if response.stop_reason == "refusal":
        return AiResult(None, "AIが応答を控えました。集計値の表示や自動所見をご利用ください。", getattr(response, "model", model))
    text = "".join(b.text for b in response.content if getattr(b, "type", None) == "text").strip()
    if not text:
        return AiResult(None, "AIから回答が得られませんでした。", getattr(response, "model", model))
    if response.stop_reason == "max_tokens":
        text += "\n\n（回答が長いため途中で終了しました）"
    return AiResult(text, None, getattr(response, "model", model))
