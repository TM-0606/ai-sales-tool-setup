"""CSV売上集計アプリ（Streamlit画面）。仕様は SPEC.md を参照。"""

import altair as alt
import pandas as pd
import streamlit as st

from sales import excel_filename, load_files, monthly_sales, summarize, to_excel

MAX_ERRORS_SHOWN = 100

st.set_page_config(page_title="CSV売上集計アプリ", layout="wide")
st.title("CSV売上集計アプリ")
st.caption(
    "UTF-8のCSVを1つ以上選択してください。必須列：日付（YYYY-MM-DD）、商品名、数量（0以上の整数）、単価（0以上の整数）"
)

uploaded_files = st.file_uploader(
    "売上CSVを選択してください（複数可）", type="csv", accept_multiple_files=True
)
if not uploaded_files:
    st.info("CSVをアップロードすると集計結果が表示されます。sample_data フォルダーのサンプルで試せます。")
    st.stop()

result = load_files([(f.name, f.getvalue()) for f in uploaded_files])

if not result.ok:
    # 集計結果は一切表示しない（不完全な数字が使われるのを防ぐ）
    st.error(
        f"不正なデータが {len(result.errors)} 件見つかったため、集計を中止しました。"
        "下の一覧を確認し、CSVを修正してからアップロードし直してください。"
    )
    # エラー文にはCSVの値が含まれるため、Markdownとして解釈されない表形式で表示する
    # （値に [リンク](...) などが書かれていても、リンクや装飾にならない）
    st.dataframe(
        pd.DataFrame({"エラー内容": result.errors[:MAX_ERRORS_SHOWN]}),
        hide_index=True,
        width="stretch",
    )
    if len(result.errors) > MAX_ERRORS_SHOWN:
        st.warning(f"ほか {len(result.errors) - MAX_ERRORS_SHOWN} 件のエラーがあります（先頭{MAX_ERRORS_SHOWN}件を表示）。")
    st.stop()

details = result.details
summary = summarize(details)
monthly = monthly_sales(details)

col1, col2, col3 = st.columns(3)
col1.metric("売上合計", f"{summary.total_sales:,} 円")
col2.metric("販売数量", f"{summary.total_quantity:,}")
col3.metric("明細件数", f"{summary.row_count:,}")

def monthly_bar_chart(monthly: pd.DataFrame) -> alt.LayerChart:
    """棒グラフ：月ごとの売上金額を並べて比較する。年月は文字として扱い「2026-11」の形のまま表示する。"""
    base = alt.Chart(monthly).encode(
        x=alt.X("年月:N", sort=None, title="年月", axis=alt.Axis(labelAngle=0)),
        y=alt.Y("売上金額:Q", title="売上金額（円）", axis=alt.Axis(format=",d")),
        tooltip=["年月", alt.Tooltip("売上金額:Q", format=",d", title="売上金額（円）")],
    )
    bars = base.mark_bar()
    # 棒の上に金額を表示し、グラフを見るだけで値が分かるようにする
    labels = base.mark_text(dy=-8, size=13).encode(text=alt.Text("売上金額:Q", format=",d"))
    return bars + labels


def monthly_pie_chart(monthly: pd.DataFrame) -> alt.LayerChart:
    """円グラフ：月ごとの売上金額の構成比。"""
    total = monthly["売上金額"].sum()
    pie_data = monthly.assign(
        構成比=monthly["売上金額"] / total if total else 0.0,
        順番=range(len(monthly)),
    )
    base = alt.Chart(pie_data).encode(
        theta=alt.Theta("売上金額:Q", stack=True),
        order=alt.Order("順番:Q"),  # 古い月から時計回りに並べる
    )
    pie = base.mark_arc(outerRadius=120).encode(
        color=alt.Color("年月:N", sort=None, legend=alt.Legend(title="年月")),
        tooltip=[
            "年月",
            alt.Tooltip("売上金額:Q", format=",d", title="売上金額（円）"),
            alt.Tooltip("構成比:Q", format=".1%"),
        ],
    )
    labels = base.mark_text(radius=150, size=13).encode(text=alt.Text("構成比:Q", format=".1%"))
    return pie + labels


st.subheader("月別売上")
table_col, chart_col = st.columns([1, 2])
with table_col:
    st.dataframe(monthly, hide_index=True, width="stretch")
with chart_col:
    # 月ごとの比較は棒グラフを標準表示にし、構成比を見たいときだけ円グラフに切り替える
    bar_tab, pie_tab = st.tabs(["棒グラフ（月ごとの比較）", "円グラフ（構成比）"])
    with bar_tab:
        st.altair_chart(monthly_bar_chart(monthly), width="stretch")
    with pie_tab:
        st.altair_chart(monthly_pie_chart(monthly), width="stretch")

st.subheader("明細一覧")
st.dataframe(details, hide_index=True, width="stretch")

st.download_button(
    "集計結果をExcelでダウンロード",
    data=to_excel(details),
    file_name=excel_filename(),
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
