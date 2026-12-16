"""ダッシュボード用のグラフ（Altair）。色数を絞り、金額は桁区切りで表示する。"""

from __future__ import annotations

import altair as alt
import pandas as pd

from .mapping import STORE

PRIMARY = "#2F6FB3"
MUTED = "#9AA8B8"


def monthly_chart(monthly: pd.DataFrame) -> alt.LayerChart:
    """月別売上の棒グラフ。前年同月の売上があれば折れ線で重ねる。"""
    data = monthly.assign(
        前月比表示=monthly["前月比"].map(lambda v: "—" if pd.isna(v) else f"{v:+.1%}"),
        前年同月比表示=monthly["前年同月比"].map(lambda v: "—" if pd.isna(v) else f"{v:+.1%}"),
    )
    tooltip = [
        alt.Tooltip("年月:N", title="年月"),
        alt.Tooltip("売上金額:Q", title="売上金額（円）", format=",d"),
        alt.Tooltip("前月比表示:N", title="前月比"),
        alt.Tooltip("前年同月売上:Q", title="前年同月（円）", format=",d"),
        alt.Tooltip("前年同月比表示:N", title="前年同月比"),
        alt.Tooltip("注記:N", title="注記"),
    ]
    x = alt.X("年月:N", sort=None, title=None, axis=alt.Axis(labelAngle=-45 if len(monthly) > 12 else 0))
    bars = (
        alt.Chart(data)
        .mark_bar(color=PRIMARY, cornerRadiusTopLeft=2, cornerRadiusTopRight=2)
        .encode(x=x, y=alt.Y("売上金額:Q", title="売上金額（円）", axis=alt.Axis(format=",d")), tooltip=tooltip)
    )
    layers = [bars]
    if data["前年同月売上"].notna().any():
        line = (
            alt.Chart(data.dropna(subset=["前年同月売上"]))
            .mark_line(point=True, color=MUTED, strokeDash=[4, 3])
            .encode(x=x, y="前年同月売上:Q", tooltip=tooltip)
        )
        layers.append(line)
    return alt.layer(*layers).properties(height=320)


def ranking_chart(ranking: pd.DataFrame, key: str = "商品名") -> alt.Chart:
    """横棒グラフ（売上の大きい順に上から並べる）。"""
    return (
        alt.Chart(ranking)
        .mark_bar(color=PRIMARY)
        .encode(
            y=alt.Y(f"{key}:N", sort=None, title=None, axis=alt.Axis(labelLimit=220)),
            x=alt.X("売上金額:Q", title="売上金額（円）", axis=alt.Axis(format=",d")),
            tooltip=[
                alt.Tooltip(f"{key}:N"),
                alt.Tooltip("売上金額:Q", title="売上金額（円）", format=",d"),
                alt.Tooltip("販売数量:Q", format=",d"),
                alt.Tooltip("構成比:Q", format=".1%"),
            ],
        )
        .properties(height=max(160, 28 * len(ranking)))
    )


def store_trend_chart(store_monthly: pd.DataFrame) -> alt.Chart:
    """店舗別の月別売上推移（折れ線）。"""
    return (
        alt.Chart(store_monthly)
        .mark_line(point=True)
        .encode(
            x=alt.X("年月:N", sort=None, title=None),
            y=alt.Y("売上金額:Q", title="売上金額（円）", axis=alt.Axis(format=",d")),
            color=alt.Color(f"{STORE}:N", title="店舗"),
            tooltip=[alt.Tooltip("年月:N"), alt.Tooltip(f"{STORE}:N"), alt.Tooltip("売上金額:Q", title="売上金額（円）", format=",d")],
        )
        .properties(height=300)
    )
