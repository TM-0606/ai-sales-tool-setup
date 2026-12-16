"""売上分析・Excel業務自動化システム（v2）— Streamlit 管理画面。

起動：  python -m streamlit run streamlit_app.py

画面は「データ取込 → 列名マッピング → データ品質 → ダッシュボード → レポート出力」の順に進む。
処理の中身はすべて salesapp パッケージにあり、この画面は入力の受け渡しと表示だけを担当する。
v1（シンプル集計版）は app.py として互換性のために残している。
"""

from __future__ import annotations

import hashlib
import re
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from salesapp import __version__
from salesapp.ai_insights import ai_status, build_ai_payload, generate_ai_comment, local_insights, payload_text
from salesapp.analytics import NOTE_NO_DATA, date_range, format_rate, format_yen, store_monthly
from salesapp.charts import monthly_chart, ranking_chart, store_trend_chart
from salesapp.issues import ERROR, WARNING, issues_to_frame
from salesapp.loader import ENCODING_LABELS, file_digest, file_kind, list_sheets, read_file
from salesapp.mapping import STANDARD_FIELDS, STORE, header_signature, validate_mapping
from salesapp.pipeline import FileOptions, dataset_from_read, read_all, resolve_mapping
from salesapp.reports import LARGE_DETAIL_ROWS, ReportData, prepare_report, report_filename, to_excel_report, to_pdf_report

ROOT = Path(__file__).resolve().parent
SAMPLE_DIR = ROOT / "sample_data" / "v2"
SAMPLE_ERROR_FILE = "エラー確認用_不正データ.csv"

PAGE_IMPORT = "データ取込"
PAGE_MAPPING = "列名マッピング"
PAGE_QUALITY = "データ品質"
PAGE_DASHBOARD = "ダッシュボード"
PAGE_REPORT = "レポート出力"
PAGE_AI = "AI分析（任意）"
PAGES = [PAGE_IMPORT, PAGE_MAPPING, PAGE_QUALITY, PAGE_DASHBOARD, PAGE_REPORT, PAGE_AI]
PAGE_ICONS = {
    PAGE_IMPORT: ":material/upload_file:",
    PAGE_MAPPING: ":material/swap_horiz:",
    PAGE_QUALITY: ":material/fact_check:",
    PAGE_DASHBOARD: ":material/monitoring:",
    PAGE_REPORT: ":material/description:",
    PAGE_AI: ":material/lightbulb:",
}
NONE_OPTION = "（選択しない）"
MAX_ISSUES_SHOWN = 1000

YEN = st.column_config.NumberColumn(format="localized")
PERCENT = st.column_config.NumberColumn(format="percent")


# ---- 共通 -------------------------------------------------------------------------

_MD_SPECIAL = re.compile(r"([\\`*_{}\[\]()#+\-.!|<>~$:])")


def md(text: object) -> str:
    """データ由来の文字列（ファイル名など）をMarkdownとして解釈させないためのエスケープ。"""
    return _MD_SPECIAL.sub(r"\\\1", str(text))


def init_state() -> None:
    ss = st.session_state
    ss.setdefault("files", [])  # [(ファイル名, 中身)]
    ss.setdefault("options", {})  # ファイル名 → FileOptions
    ss.setdefault("mappings", {})  # 様式（列名の並び）→ マッピング
    ss.setdefault("uploader_key", 0)
    ss.setdefault("page", PAGE_IMPORT)


def go_to(page: str) -> None:
    st.session_state["page"] = page


def add_files(new_files: list[tuple[str, bytes]]) -> list[str]:
    """ファイルを追加する。同じ名前のファイルは置き換える。置き換えた名前を返す。"""
    ss = st.session_state
    replaced = []
    files = list(ss.files)
    for name, data in new_files:
        names = [n for n, _ in files]
        if name in names:
            files[names.index(name)] = (name, data)
            replaced.append(name)
        else:
            files.append((name, data))
    ss.files = files
    ss.pop("report_files", None)
    return replaced


def remove_file(name: str) -> None:
    ss = st.session_state
    ss.files = [(n, d) for n, d in ss.files if n != name]
    ss.options.pop(name, None)


def clear_files() -> None:
    ss = st.session_state
    ss.files, ss.options, ss.mappings = [], {}, {}
    ss.pop("report_files", None)


def load_samples(kind: str) -> None:
    clear_files()
    if kind == "error":
        paths = [SAMPLE_DIR / SAMPLE_ERROR_FILE]
    else:
        paths = sorted(p for p in SAMPLE_DIR.iterdir() if p.name != SAMPLE_ERROR_FILE and file_kind(p.name))
    add_files([(p.name, p.read_bytes()) for p in paths])
    go_to(PAGE_QUALITY if kind == "error" else PAGE_DASHBOARD)


def state_key() -> str:
    """入力（ファイル・読込設定・マッピング）が変わったかを判定するためのキー。"""
    ss = st.session_state
    parts = (
        [(n, file_digest(d)) for n, d in ss.files],
        sorted((n, o.encoding, o.sheet, o.header_row) for n, o in ss.options.items()),
        sorted((sig, sorted(m.items())) for sig, m in ss.mappings.items()),
    )
    return hashlib.sha256(repr(parts).encode()).hexdigest()


def compute():
    """読込・検証の結果。入力が変わらない限り再計算しない（画面操作のたびに大きなファイルを読み直さない）。"""
    ss = st.session_state
    key = state_key()
    cached = ss.get("_computed")
    if cached and cached[0] == key:
        return cached[1], cached[2], key
    read = read_all(ss.files, ss.options)
    dataset = dataset_from_read(read, ss.mappings)
    ss["_computed"] = (key, read, dataset)
    return read, dataset, key


def unique_columns(header: list[str]) -> list[str]:
    """プレビュー表示用に、空・重複した列名を区別できる名前にする。"""
    out, seen = [], {}
    for i, col in enumerate(header, start=1):
        name = col or f"（{i}列目・見出しなし）"
        if name in seen:
            seen[name] += 1
            name = f"{name}（{seen[name]}）"
        else:
            seen[name] = 1
        out.append(name)
    return out


# ---- サイドバー -----------------------------------------------------------------------


def preset_periods(lo: date, hi: date) -> dict[str, tuple[date, date]]:
    hi_ts = pd.Timestamp(hi)
    presets = {"全期間": (lo, hi)}
    latest_month_start = hi_ts.replace(day=1).date()
    presets["最新月"] = (max(lo, latest_month_start), hi)
    presets["直近3か月"] = (max(lo, (hi_ts.replace(day=1) - pd.DateOffset(months=2)).date()), hi)
    presets["直近12か月"] = (max(lo, (hi_ts.replace(day=1) - pd.DateOffset(months=11)).date()), hi)
    for year in range(hi.year, lo.year - 1, -1):
        presets[f"{year}年"] = (max(lo, date(year, 1, 1)), min(hi, date(year, 12, 31)))
    return presets


def apply_preset() -> None:
    ss = st.session_state
    presets = ss.get("_presets", {})
    if ss.get("w_preset") in presets:
        ss["filter_preset"] = ss["w_preset"]
        ss["filter_period"] = presets[ss["w_preset"]]
        ss["w_period"] = ss["filter_period"]


def save_filters() -> None:
    """ウィジェットの値を、ページ移動しても消えない場所に保存する。

    Streamlit は表示されなかったウィジェットの状態を破棄するため、フィルターを表示しない
    ページ（データ取込など）を経由すると値が失われる。それを防ぐために別のキーへ写す。
    """
    ss = st.session_state
    if "w_period" in ss:
        ss["filter_period"] = ss["w_period"]
    if "w_stores" in ss:
        ss["filter_stores"] = ss["w_stores"]


def sidebar_filters(dataset) -> tuple[date, date, list[str] | None]:
    """期間・店舗フィルター。ダッシュボードとレポートで共通の条件を使う。"""
    ss = st.session_state
    details = dataset.details
    lo, hi = date_range(details)
    stores = sorted(details[STORE].unique().tolist()) if dataset.has(STORE) else None
    if ss.get("filter_bounds") != (lo, hi, tuple(stores or ())):
        # データが変わったら条件を初期化する
        ss["filter_bounds"] = (lo, hi, tuple(stores or ()))
        ss["filter_period"] = (lo, hi)
        ss["filter_preset"] = "全期間"
        ss["filter_stores"] = stores
        for k in ("w_period", "w_preset", "w_stores"):
            ss.pop(k, None)
    ss["_presets"] = preset_periods(lo, hi)
    ss.setdefault("w_period", ss["filter_period"])
    ss.setdefault("w_preset", ss["filter_preset"])
    if stores is not None:
        ss.setdefault("w_stores", ss["filter_stores"])

    st.sidebar.divider()
    st.sidebar.markdown("**絞り込み条件**")
    st.sidebar.selectbox("期間のクイック選択", list(ss["_presets"]), key="w_preset", on_change=apply_preset)
    period = st.sidebar.date_input(
        "期間（開始日〜終了日）", key="w_period", min_value=lo, max_value=hi, format="YYYY-MM-DD", on_change=save_filters
    )
    if isinstance(period, (list, tuple)) and len(period) == 2:
        start, end = period
    else:
        start = end = period[0] if isinstance(period, (list, tuple)) and period else lo
        st.sidebar.caption("終了日を選択してください。")
    selected_stores = None
    if stores is not None:
        selected_stores = st.sidebar.multiselect("店舗", stores, key="w_stores", on_change=save_filters)
        if not selected_stores:
            st.sidebar.warning("店舗を1つ以上選択してください。")
    st.sidebar.caption(f"データ期間：{lo:%Y-%m-%d} 〜 {hi:%Y-%m-%d}")
    return start, end, selected_stores


def current_report(dataset, data_key: str, start: date, end: date, stores: list[str] | None) -> ReportData:
    ss = st.session_state
    key = (data_key, start, end, tuple(stores) if stores is not None else None)
    cached = ss.get("_report")
    if cached and cached[0] == key:
        return cached[1]
    report = prepare_report(
        dataset.details,
        start,
        end,
        stores=stores,
        optional_fields=dataset.optional_fields,
        source_files=[n for n, _ in ss.files],
    )
    ss["_report"] = (key, report)
    return report


# ---- ページ：データ取込 ----------------------------------------------------------------


def page_import(read) -> None:
    ss = st.session_state
    st.header("データ取込")
    st.caption("売上データのCSV・Excelファイルを読み込みます。複数ファイル、CSVとExcelの混在、Shift_JISのCSVに対応しています。")

    left, right = st.columns([3, 2], gap="large")
    with left:
        uploaded = st.file_uploader(
            "売上ファイルを選択（CSV・Excel、複数可）",
            type=["csv", "xlsx"],
            accept_multiple_files=True,
            key=f"uploader_{ss.uploader_key}",
            help="1ファイル50MBまで。Excelは .xlsx 形式（マクロなし）に対応しています。",
        )
        if uploaded:
            replaced = add_files([(f.name, f.getvalue()) for f in uploaded])
            ss.uploader_key += 1  # アップロード欄を空に戻す（読み込んだファイルは下の一覧で管理する）
            if replaced:
                ss["_flash"] = f"同じ名前のファイルを置き換えました：{'、'.join(replaced)}"
            st.rerun()
    with right, st.container(border=True):
        st.markdown("**デモ用サンプルデータ（架空）**")
        st.caption("架空のカフェ3店舗・約2年分（CSV・Shift_JIS CSV・列名の異なるExcel）")
        st.button("サンプルデータで試す", on_click=load_samples, args=("normal",), type="primary", width="stretch")
        st.button("エラー確認用サンプルを読み込む", on_click=load_samples, args=("error",), width="stretch")

    if msg := ss.pop("_flash", None):
        st.info(msg)

    if not ss.files:
        st.info("ファイルを選択するか、サンプルデータで試してください。読み込んだデータはこの画面を閉じると消え、どこにも保存されません。")
        return

    head_l, head_r = st.columns([4, 1])
    head_l.subheader(f"読み込んだファイル（{len(ss.files)}件）")
    head_r.button("すべて外す", on_click=clear_files, width="stretch")

    issues_by_file: dict[str, list] = {}
    for issue in read.issues:
        issues_by_file.setdefault(issue.file, []).append(issue)

    for idx, (name, data) in enumerate(ss.files):
        kind = file_kind(name)
        opts = ss.options.get(name, FileOptions())
        file_issues = issues_by_file.get(name, [])
        n_err = sum(i.is_error for i in file_issues)
        status = f"エラー {n_err}件" if n_err else ("警告あり" if file_issues else "OK")
        with st.container(border=True):
            c1, c2, c3 = st.columns([5, 2, 1])
            c1.markdown(f"**{md(name)}**  \n{'Excel' if kind == 'xlsx' else 'CSV' if kind == 'csv' else '未対応の形式'}・{len(data) / 1024:,.0f} KB")
            (c2.error if n_err else c2.warning if file_issues else c2.success)(status)
            c3.button("外す", key=f"rm_{idx}", on_click=remove_file, args=(name,), width="stretch")

            s1, s2 = st.columns(2)
            sheet, encoding = opts.sheet, opts.encoding
            if kind == "xlsx":
                sheets, _ = list_sheets(name, data)
                if sheets:
                    current = opts.sheet if opts.sheet in sheets else sheets[0]
                    sheet = s1.selectbox("シート", sheets, index=sheets.index(current), key=f"sheet_{idx}_{name}")
            elif kind == "csv":
                enc_keys = list(ENCODING_LABELS)
                encoding = s1.selectbox(
                    "文字コード", enc_keys, index=enc_keys.index(opts.encoding), format_func=ENCODING_LABELS.get, key=f"enc_{idx}_{name}"
                )
            header_row = s2.number_input(
                "見出しの行番号（0 = 自動：最初の空でない行）",
                min_value=0,
                max_value=1000,
                value=opts.header_row or 0,
                step=1,
                key=f"hdr_{idx}_{name}",
                help="表の上にタイトル行などがある場合は、見出し（列名）がある行の番号を指定してください。",
            )
            ss.options[name] = FileOptions(encoding=encoding, sheet=sheet, header_row=int(header_row) or None)

            if kind:
                with st.expander("内容のプレビュー（先頭10行）"):
                    preview = read_file(name, data, encoding=encoding, sheet=sheet, header_row=int(header_row) or None)
                    if preview.table is not None:
                        t = preview.table
                        frame = pd.DataFrame([r for r in t.rows[:10]], columns=unique_columns(t.header), dtype=str)
                        frame.insert(0, "行番号", [str(n) for n in t.line_numbers[:10]])
                        st.dataframe(frame, hide_index=True, width="stretch")
                        st.caption(f"データ行数：{len(t.rows):,} 行" + (f"・文字コード：{ENCODING_LABELS.get(t.encoding, t.encoding)}" if t.encoding else ""))
                    else:
                        st.caption("プレビューできません（データ品質の画面で原因を確認してください）。")

    st.button("次へ：列名マッピングを確認する →", on_click=go_to, args=(PAGE_MAPPING,), type="primary")


# ---- ページ：列名マッピング --------------------------------------------------------------


def page_mapping(read) -> None:
    ss = st.session_state
    st.header("列名マッピング")
    st.caption("ファイルの列名を、このシステムの項目に対応付けます。列名から自動で候補を提案しています。内容を確認し、違っていれば選び直してください。")
    if not read.tables:
        st.info("読み込めたファイルがありません。「データ取込」でファイルを読み込んでください。")
        return

    for n, sig in enumerate(read.signatures, start=1):
        tables = [t for t in read.tables if header_signature(t.header) == sig]
        sig_id = hashlib.md5(repr(sig).encode()).hexdigest()[:10]
        with st.container(border=True):
            st.subheader(f"様式 {n}")
            st.caption("対象ファイル：" + md("、".join(t.source_label for t in tables)))
            current = resolve_mapping(tables[0], ss.mappings)
            options = [NONE_OPTION] + [c for c in sig if c]
            cols = st.columns(2)
            new_mapping = {}
            for i, field in enumerate(STANDARD_FIELDS):
                default = current.get(field.key)
                choice = cols[i % 2].selectbox(
                    f"{field.key}（{'必須' if field.required else '任意'}）",
                    options,
                    index=options.index(default) if default in options else 0,
                    key=f"map_{sig_id}_{field.key}",
                    help=field.description,
                )
                new_mapping[field.key] = None if choice == NONE_OPTION else choice
            ss.mappings[sig] = new_mapping

            problems = validate_mapping(new_mapping, list(sig))
            if problems:
                for p in problems:
                    st.error(p)
            else:
                st.success("対応付けに問題はありません。")
                t = tables[0]
                preview = pd.DataFrame(
                    {key: [r[t.header.index(col)] for r in t.rows[:5]] for key, col in new_mapping.items() if col},
                    dtype=str,
                )
                st.caption("対応付けた結果（先頭5行）")
                st.dataframe(preview, hide_index=True, width="stretch")

    st.button("次へ：データ品質を確認する →", on_click=go_to, args=(PAGE_QUALITY,), type="primary")


# ---- ページ：データ品質 -----------------------------------------------------------------


def page_quality(read, dataset) -> None:
    st.header("データ品質")
    st.caption("不正な日付・数量・単価、空欄、重複ファイル、重複明細、列構造の誤りなどを確認します。エラーが1件でもあると、誤った数字を出さないために集計を行いません。")
    ss = st.session_state
    if not ss.files:
        st.info("「データ取込」でファイルを読み込んでください。")
        return

    errors, warnings = dataset.errors, dataset.warnings
    c1, c2, c3 = st.columns(3)
    with c1.container(border=True):
        st.metric("明細件数", f"{len(dataset.details):,}" if dataset.ok else "—")
    with c2.container(border=True):
        st.metric("エラー", f"{len(errors):,} 件")
    with c3.container(border=True):
        st.metric("警告", f"{len(warnings):,} 件")

    if errors:
        st.error(f"エラーが {len(errors):,} 件あります。集計は行いません。元のファイルを修正して読み込み直してください。")
    elif warnings:
        st.warning("集計できますが、確認していただきたい点があります（警告）。重複明細は自動では削除しません。")
        st.button("ダッシュボードを見る →", on_click=go_to, args=(PAGE_DASHBOARD,), type="primary")
    else:
        st.success("問題は見つかりませんでした。")
        st.button("ダッシュボードを見る →", on_click=go_to, args=(PAGE_DASHBOARD,), type="primary")

    if dataset.issues:
        view = st.segmented_control("表示", ["すべて", "エラーのみ", "警告のみ"], default="すべて", key="issue_filter")
        frame = issues_to_frame(dataset.issues)
        frame["_order"] = frame["区分"].map({ERROR: 0, WARNING: 1})
        frame["_row"] = pd.to_numeric(frame["行番号"], errors="coerce")
        frame = frame.sort_values(["_order", "ファイル名", "シート", "_row"], kind="stable").drop(columns=["_order", "_row"])
        if view == "エラーのみ":
            frame = frame[frame["区分"] == ERROR]
        elif view == "警告のみ":
            frame = frame[frame["区分"] == WARNING]
        # 表のセルはMarkdownとして解釈されないため、データ由来の文字列も安全に表示できる
        st.dataframe(frame.head(MAX_ISSUES_SHOWN), hide_index=True, width="stretch")
        if len(frame) > MAX_ISSUES_SHOWN:
            st.caption(f"先頭 {MAX_ISSUES_SHOWN:,} 件を表示しています（全 {len(frame):,} 件）。")

    if dataset.ok:
        with st.expander("正規化後の明細（先頭100行）"):
            preview = dataset.details.head(100).copy()
            preview["日付"] = preview["日付"].dt.strftime("%Y-%m-%d")
            st.dataframe(preview, hide_index=True, width="stretch")


# ---- ページ：ダッシュボード ---------------------------------------------------------------


def show_not_ready(dataset) -> None:
    if not st.session_state.files:
        st.info("「データ取込」でファイルを読み込むか、サンプルデータで試してください。")
        st.button("データ取込へ", on_click=go_to, args=(PAGE_IMPORT,), type="primary")
    else:
        st.error(f"データにエラーが {len(dataset.errors):,} 件あるため、集計を表示できません。")
        st.button("データ品質を確認する", on_click=go_to, args=(PAGE_QUALITY,), type="primary")


def kpi_cards(report: ReportData) -> None:
    k, cmp = report.kpis, report.comparison
    cards = [
        ("総売上", format_yen(k.total_sales), f"{format_rate(cmp.change_rate)} 前年同期比" if cmp.available and cmp.change_rate is not None else None,
         "対象期間の売上金額（数量×単価）の合計。前年同期比は、1年前の同じ期間のデータがそろっている場合だけ表示します。"),
        ("売上明細件数", f"{k.row_count:,} 件", None, "読み込んだ明細（データ行）の件数です。注文件数ではありません。"),
        ("販売数量", f"{k.total_quantity:,}", None, "数量の合計です。"),
        ("平均明細金額", format_yen(k.avg_line_amount), None, "総売上 ÷ 明細件数。1注文あたりの金額（客単価）ではありません。"),
    ]
    if k.order_count is not None:
        cards += [
            ("注文件数", f"{k.order_count:,} 件", None, "注文IDの種類の数です。"),
            ("平均注文額", format_yen(k.avg_order_value), None, "総売上 ÷ 注文件数（1注文あたりの金額）。"),
        ]
    per_row = 4
    for i in range(0, len(cards), per_row):
        cols = st.columns(per_row)
        for col, (label, value, delta, help_text) in zip(cols, cards[i : i + per_row]):
            with col.container(border=True):
                st.metric(label, value, delta=delta, help=help_text)


def page_dashboard(dataset, report: ReportData | None) -> None:
    st.header("ダッシュボード")
    if report is None:
        show_not_ready(dataset)
        return
    st.caption(md(f"対象期間：{report.period_label}　／　店舗：{report.store_label}"))
    kpi_cards(report)

    notes = report.monthly[report.monthly["注記"] != ""]
    if len(notes):
        text = "、".join(f"{r.年月}（{r.注記}）" for r in notes.itertuples())
        st.caption(md(f"注記：{text}。月の途中までのデータやデータのない月は、前月比・前年同月比の解釈に注意してください。"))
        if (notes["注記"].str.contains(NOTE_NO_DATA)).any():
            st.warning("データのない月があります。ファイルの読み込み漏れがないか確認してください。")

    tabs = st.tabs(["月別推移", "商品別ランキング", "店舗別比較", "明細データ"])
    with tabs[0]:
        if len(report.monthly):
            st.altair_chart(monthly_chart(report.monthly), width="stretch")
            st.caption("棒：各月の売上　点線：前年同月の売上（データがある月のみ）")
            table = report.monthly[["年月", "売上金額", "販売数量", "明細件数", "前月比", "前年同月売上", "前年同月比", "注記"]].copy()
            # 算出できない比較は「—」と表示する（空欄や None より意味が伝わりやすい）
            table["前月比"] = table["前月比"].map(format_rate)
            table["前年同月比"] = table["前年同月比"].map(format_rate)
            table["前年同月売上"] = table["前年同月売上"].map(lambda v: "—" if pd.isna(v) else f"{int(v):,}")
            st.dataframe(
                table,
                hide_index=True,
                width="stretch",
                column_config={
                    "売上金額": YEN,
                    "販売数量": YEN,
                    "明細件数": YEN,
                    "前月比": st.column_config.TextColumn(alignment="right"),
                    "前年同月売上": st.column_config.TextColumn(alignment="right"),
                    "前年同月比": st.column_config.TextColumn(alignment="right"),
                },
            )
        else:
            st.info("対象期間にデータがありません。")
    with tabs[1]:
        products = report.products
        if len(products):
            top = st.slider("表示する商品数", min_value=1, max_value=max(1, min(50, len(products))), value=min(10, len(products)), key="top_n")
            st.altair_chart(ranking_chart(products.head(top)), width="stretch")
            st.dataframe(
                products[["順位", "商品名", "売上金額", "販売数量", "明細件数", "構成比"]],
                hide_index=True,
                width="stretch",
                column_config={"売上金額": YEN, "販売数量": YEN, "明細件数": YEN, "構成比": PERCENT},
            )
        else:
            st.info("対象期間にデータがありません。")
    with tabs[2]:
        if report.stores is None:
            st.info("店舗の列がないため、店舗別比較は利用できません。店舗の列があるファイルでは「列名マッピング」で「店舗」を割り当てると表示されます。")
        elif len(report.stores):
            left, right = st.columns([2, 3])
            with left:
                st.altair_chart(ranking_chart(report.stores, STORE), width="stretch")
            with right:
                trend = store_monthly(report.details)
                st.altair_chart(store_trend_chart(trend), width="stretch")
            st.dataframe(
                report.stores[["順位", STORE, "売上金額", "販売数量", "明細件数", "構成比", "平均明細金額"]].round({"平均明細金額": 0}),
                hide_index=True,
                width="stretch",
                column_config={"売上金額": YEN, "販売数量": YEN, "明細件数": YEN, "構成比": PERCENT, "平均明細金額": YEN},
            )
        else:
            st.info("対象期間にデータがありません。")
    with tabs[3]:
        details = report.details.copy()
        details["日付"] = details["日付"].dt.strftime("%Y-%m-%d")
        st.caption(f"{len(details):,} 行")
        st.dataframe(details, hide_index=True, width="stretch", column_config={"単価": YEN, "売上金額": YEN, "数量": YEN})


# ---- ページ：レポート出力 ----------------------------------------------------------------


def page_report(dataset, report: ReportData | None) -> None:
    ss = st.session_state
    st.header("レポート出力")
    if report is None:
        show_not_ready(dataset)
        return
    st.caption("ダッシュボードと同じ条件・同じ数値で、ExcelとPDFのレポートを作成します。条件は左のサイドバーで変更できます。")
    with st.container(border=True):
        info = pd.DataFrame(
            {
                "項目": ["対象期間", "店舗", "対象ファイル"] + [label for label, _, _ in report.kpi_rows()],
                "内容": [report.period_label, report.store_label, "、".join(report.source_files)]
                + [format_yen(v) if kind == "yen" else f"{v:,}" for _, v, kind in report.kpi_rows()],
            }
        )
        st.dataframe(info, hide_index=True, width="stretch")

    rows = len(report.details)
    include_details = st.checkbox(
        f"Excelレポートに明細シートを含める（{rows:,} 行）",
        value=rows <= LARGE_DETAIL_ROWS,
        help=f"明細が {LARGE_DETAIL_ROWS:,} 行を超えると作成に数十秒かかるため、既定では省略します。集計値は明細の有無に関係なく同じです。",
    )
    key = (ss["_report"][0], include_details)  # 条件（データ・期間・店舗・明細の有無）が変わったら作り直す
    if st.button("レポートを作成する", type="primary"):
        with st.spinner("作成しています…"):
            ss["report_files"] = (key, report.created_at, to_excel_report(report, include_details), to_pdf_report(report))
    files = ss.get("report_files")
    if files and files[0] == key:
        _, created, xlsx, pdf = files
        st.success(f"作成しました（作成日時：{created:%Y-%m-%d %H:%M}）。")
        c1, c2 = st.columns(2)
        c1.download_button(
            "Excelレポートをダウンロード",
            data=xlsx,
            file_name=report_filename("xlsx", created),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            icon=":material/table_view:",
            width="stretch",
        )
        c2.download_button(
            "PDFレポートをダウンロード",
            data=pdf,
            file_name=report_filename("pdf", created),
            mime="application/pdf",
            icon=":material/picture_as_pdf:",
            width="stretch",
        )
        st.caption("Excel：概要・月別売上・商品別ランキング・店舗別（店舗列がある場合）・明細のシートとグラフ。PDF：A4の報告用資料。")


# ---- ページ：AI分析（任意） -----------------------------------------------------------------


def page_ai(dataset, report: ReportData | None) -> None:
    ss = st.session_state
    st.header("AI分析（任意）")
    if report is None:
        show_not_ready(dataset)
        return
    st.caption(md(f"対象期間：{report.period_label}　／　店舗：{report.store_label}"))

    with st.container(border=True):
        st.subheader("自動所見")
        st.caption("集計値から機械的に作成した所見です（外部への送信なし）。原因の推測は含みません。")
        for line in local_insights(report):
            st.markdown("- " + md(line))

    with st.container(border=True):
        st.subheader("AIによる分析コメント")
        status = ai_status()
        if not status.enabled:
            st.info(status.reason)
            st.caption(
                "AI機能は既定で無効です。有効にすると、下で確認できる「集計値」だけを外部のAIサービス（Anthropic社のClaude API）へ送信します。"
                "明細データ・ファイル名は送信しません。設定方法は README の「AI分析（任意機能）」を参照してください。"
            )
            return
        st.caption(f"送信先：Anthropic Claude API（モデル：{status.model}）。明細データ・ファイル名は送信しません。")
        mask = st.checkbox("商品名・店舗名を伏せて送信する（「商品1」「店舗A」などに置き換え）", value=True, key="ai_mask")
        payload = build_ai_payload(report, mask_names=mask)
        text = payload_text(payload)
        with st.expander("送信する内容を確認する（この内容だけが送信されます）", expanded=False):
            st.code(text, language="json")
        consent = st.checkbox("上記の送信内容を確認し、外部のAIサービスへ送信することに同意します", key="ai_consent")
        payload_key = hashlib.sha256(text.encode()).hexdigest()
        if st.button("AIコメントを作成する", type="primary", disabled=not consent):
            with st.spinner("AIが分析しています…"):
                ss["ai_result"] = (payload_key, generate_ai_comment(payload, consent=consent))
        cached = ss.get("ai_result")
        if cached and cached[0] == payload_key:
            result = cached[1]
            if result.error:
                st.warning(result.error)
            else:
                st.markdown(md(result.text).replace("\n", "  \n"))
                st.caption(
                    f"生成：{result.model}。AIによる参考コメントです。数値は上の集計結果・レポートで必ず確認してください。"
                    "原因や施策は仮説であり、データだけでは判断できません。"
                )


# ---- 画面全体 ----------------------------------------------------------------------------


def main() -> None:
    st.set_page_config(page_title="売上分析システム", page_icon=":material/monitoring:", layout="wide")
    st.markdown(
        """<style>
        [data-testid="stMetricValue"] { font-size: 1.55rem; }
        [data-testid="stSidebar"] [data-testid="stRadio"] label { padding: 0.15rem 0; }
        .block-container { padding-top: 2.2rem; }
        </style>""",
        unsafe_allow_html=True,  # 固定のCSSのみ。データ由来の文字列は含めない
    )
    init_state()
    read, dataset, data_key = compute()

    with st.sidebar:
        st.markdown("### :material/monitoring: 売上分析システム")
        st.caption("中小企業向け 売上分析・Excel業務自動化")
        st.radio("メニュー", PAGES, key="page", format_func=lambda p: f"{PAGE_ICONS[p]} {p}", label_visibility="collapsed")
        ss = st.session_state
        if ss.files:
            status = "集計できます" if dataset.ok else f"エラー {len(dataset.errors)}件"
            st.caption(f"読込ファイル：{len(ss.files)}件　／　{status}")

    page = st.session_state.page
    report = None
    if page in (PAGE_DASHBOARD, PAGE_REPORT, PAGE_AI) and dataset.ok:
        start, end, stores = sidebar_filters(dataset)
        report = current_report(dataset, data_key, start, end, stores)

    st.sidebar.divider()
    st.sidebar.caption(f"v{__version__}　データはこのアプリ内でのみ処理し、保存しません。")

    if page == PAGE_IMPORT:
        page_import(read)
    elif page == PAGE_MAPPING:
        page_mapping(read)
    elif page == PAGE_QUALITY:
        page_quality(read, dataset)
    elif page == PAGE_DASHBOARD:
        page_dashboard(dataset, report)
    elif page == PAGE_REPORT:
        page_report(dataset, report)
    elif page == PAGE_AI:
        page_ai(dataset, report)


main()
