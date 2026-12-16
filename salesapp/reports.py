"""レポート生成：Excel（グラフ付き）と PDF（日本語フォント埋め込み）。

画面とレポートの数値を一致させるため、どちらも prepare_report() が作る ReportData を使う。
画面側も同じ ReportData を表示する。
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd

from sales import _neutralize_formulas  # v1 の数式インジェクション対策を再利用する

from .analytics import (
    Kpis,
    PeriodComparison,
    compute_kpis,
    filter_details,
    format_rate,
    monthly_summary,
    previous_year_comparison,
    product_ranking,
    store_comparison,
)
from .mapping import STORE

FONT_PATH = Path(__file__).resolve().parent.parent / "assets" / "fonts" / "BIZUDGothic-Regular.ttf"
FONT_NAME = "BIZUDGothic"
PDF_TOP_PRODUCTS = 20
# これを超える明細数では、Excelレポートの「明細」シートを既定で省略できるようにする（作成に時間がかかるため）
LARGE_DETAIL_ROWS = 100_000


@dataclass
class ReportData:
    """画面・Excel・PDF に共通の集計結果。"""

    start: date
    end: date
    created_at: datetime
    kpis: Kpis
    monthly: pd.DataFrame
    products: pd.DataFrame
    stores: pd.DataFrame | None
    comparison: PeriodComparison
    details: pd.DataFrame
    store_filter: list[str] | None = None
    source_files: list[str] = field(default_factory=list)

    @property
    def period_label(self) -> str:
        return f"{self.start:%Y-%m-%d} 〜 {self.end:%Y-%m-%d}"

    @property
    def store_label(self) -> str:
        if self.store_filter is None:
            return "すべて"
        return "、".join(self.store_filter) if self.store_filter else "（選択なし）"

    def kpi_rows(self) -> list[tuple[str, object, str]]:
        """（項目, 値, 表示形式）の一覧。注文IDがない場合は注文系の指標を含めない。"""
        k = self.kpis
        rows: list[tuple[str, object, str]] = [
            ("総売上", k.total_sales, "yen"),
            ("売上明細件数", k.row_count, "count"),
            ("販売数量", k.total_quantity, "count"),
            ("平均明細金額（1明細あたり）", k.avg_line_amount, "yen"),
        ]
        if k.order_count is not None:
            rows += [("注文件数", k.order_count, "count"), ("平均注文額（1注文あたり）", k.avg_order_value, "yen")]
        return rows


def prepare_report(
    base: pd.DataFrame,
    start: date,
    end: date,
    *,
    stores: list[str] | None = None,
    optional_fields: tuple[str, ...] = (),
    source_files: list[str] | None = None,
    created_at: datetime | None = None,
) -> ReportData:
    """base（全期間の明細）から、期間・店舗で絞り込んだレポート用の集計を作る。"""
    by_store = filter_details(base, stores=stores)
    selected = filter_details(by_store, start, end)
    kpis = compute_kpis(selected, optional_fields)
    return ReportData(
        start=start,
        end=end,
        created_at=created_at or datetime.now().replace(microsecond=0),
        kpis=kpis,
        monthly=monthly_summary(by_store, start, end),
        products=product_ranking(selected),
        stores=store_comparison(selected) if STORE in optional_fields else None,
        comparison=previous_year_comparison(by_store, start, end, kpis.total_sales),
        details=selected,
        store_filter=stores,
        source_files=list(source_files or []),
    )


def report_filename(ext: str, now: datetime | None = None) -> str:
    return f"売上レポート_{(now or datetime.now()):%Y%m%d_%H%M}.{ext}"


def _comparison_text(c: PeriodComparison) -> str:
    if not c.available:
        return "算出不可（前年同期間のデータが揃っていません）"
    return f"{format_rate(c.change_rate)}（前年同期 {c.previous_sales:,} 円、{c.previous_start:%Y-%m-%d}〜{c.previous_end:%Y-%m-%d}）"


# ---- Excel ------------------------------------------------------------------------


def to_excel_report(report: ReportData, include_details: bool = True) -> bytes:
    """概要・月別売上・商品別ランキング・（店舗別）・明細のシートを持つExcelを作る。

    include_details=False のときは明細シートを作らない（概要シートにその旨を記載する）。
    """
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="E8EEF7")
    bold = Font(bold=True)

    def write_table(ws, frame: pd.DataFrame, start_row: int, formats: dict[str, str]) -> tuple[int, int]:
        cols = list(frame.columns)
        for j, col in enumerate(cols, start=1):
            c = ws.cell(row=start_row, column=j, value=col)
            c.font, c.fill = bold, header_fill
        for i, row in enumerate(frame.itertuples(index=False), start=start_row + 1):
            for j, (col, value) in enumerate(zip(cols, row), start=1):
                if value is None or (not isinstance(value, str) and pd.isna(value)):
                    value = None
                elif isinstance(value, pd.Timestamp):
                    value = value.to_pydatetime().date()
                elif hasattr(value, "item"):
                    value = value.item()  # numpy の数値を Python の数値に
                c = ws.cell(row=i, column=j, value=value)
                if col in formats:
                    c.number_format = formats[col]
        for j, col in enumerate(cols, start=1):
            width = max([len(str(col))] + [len(str(v)) for v in frame[col].head(200)]) * 1.6 + 2
            ws.column_dimensions[get_column_letter(j)].width = min(max(width, 10), 50)
        return start_row, start_row + len(frame)

    yen, count, pct = "#,##0", "#,##0", "+0.0%;-0.0%;0.0%"

    # 概要
    ws = wb.active
    ws.title = "概要"
    ws["A1"] = "売上分析レポート"
    ws["A1"].font = Font(bold=True, size=14)
    info = [
        ("対象期間", report.period_label),
        ("店舗", report.store_label),
        ("作成日時", f"{report.created_at:%Y-%m-%d %H:%M}"),
        ("対象ファイル", "、".join(report.source_files) if report.source_files else "—"),
        ("明細シート", "あり" if include_details else f"省略（明細 {len(report.details):,} 行。画面の設定で含めることができます）"),
    ]
    for i, (k, v) in enumerate(info, start=3):
        ws.cell(row=i, column=1, value=k).font = bold
        ws.cell(row=i, column=2, value=v)
    row = 3 + len(info) + 1
    ws.cell(row=row, column=1, value="指標").font = bold
    ws.cell(row=row, column=2, value="値").font = bold
    for label, value, kind in report.kpi_rows():
        row += 1
        ws.cell(row=row, column=1, value=label)
        c = ws.cell(row=row, column=2, value=None if value is None else (round(value) if kind == "yen" else value))
        c.number_format = yen if kind == "yen" else count
    row += 1
    ws.cell(row=row, column=1, value="前年同期比")
    ws.cell(row=row, column=2, value=_comparison_text(report.comparison))
    row += 2
    ws.cell(row=row, column=1, value="注記").font = bold
    ws.cell(row=row + 1, column=1, value="・平均明細金額は「総売上 ÷ 明細件数」です。1注文あたりの金額ではありません。")
    ws.cell(row=row + 2, column=1, value="・前月比・前年同月比は、比較元の月にデータがない場合は空欄です。")
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 60
    for r in ws.iter_rows():
        for c in r:
            c.alignment = Alignment(vertical="top", wrap_text=c.column == 2)

    # 月別売上
    ws = wb.create_sheet("月別売上")
    monthly = report.monthly[["年月", "売上金額", "販売数量", "明細件数", "前月比", "前年同月比", "注記"]]
    first, last = write_table(ws, monthly, 1, {"売上金額": yen, "販売数量": count, "明細件数": count, "前月比": pct, "前年同月比": pct})
    if len(monthly):
        chart = BarChart()
        chart.title = "月別売上"
        chart.y_axis.title = "売上金額（円）"
        chart.y_axis.numFmt = "#,##0"
        chart.legend = None
        chart.add_data(Reference(ws, min_col=2, min_row=first, max_row=last), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=first + 1, max_row=last))
        chart.width, chart.height = 22, 10
        ws.add_chart(chart, "I2")

    # 商品別ランキング
    ws = wb.create_sheet("商品別ランキング")
    products = report.products[["順位", "商品名", "売上金額", "販売数量", "明細件数", "構成比"]]
    first, last = write_table(ws, products, 1, {"売上金額": yen, "販売数量": count, "明細件数": count, "構成比": "0.0%"})
    if len(products):
        top = min(last, first + 10)
        chart = BarChart()
        chart.type = "bar"
        chart.title = "売上上位10商品"
        chart.legend = None
        chart.x_axis.scaling.orientation = "maxMin"  # 1位を上に
        chart.y_axis.numFmt = "#,##0"
        chart.add_data(Reference(ws, min_col=3, min_row=first, max_row=top), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=2, min_row=first + 1, max_row=top))
        chart.width, chart.height = 20, 10
        ws.add_chart(chart, "H2")

    # 店舗別
    if report.stores is not None:
        ws = wb.create_sheet("店舗別")
        stores = report.stores[["順位", STORE, "売上金額", "販売数量", "明細件数", "構成比"]]
        first, last = write_table(ws, stores, 1, {"売上金額": yen, "販売数量": count, "明細件数": count, "構成比": "0.0%"})
        if len(stores):
            chart = BarChart()
            chart.title = "店舗別売上"
            chart.legend = None
            chart.y_axis.numFmt = "#,##0"
            chart.add_data(Reference(ws, min_col=3, min_row=first, max_row=last), titles_from_data=True)
            chart.set_categories(Reference(ws, min_col=2, min_row=first + 1, max_row=last))
            chart.width, chart.height = 18, 9
            ws.add_chart(chart, "H2")

    # 明細
    if include_details:
        ws = wb.create_sheet("明細")
        write_table(ws, report.details, 1, {"日付": "yyyy-mm-dd", "数量": count, "単価": yen, "売上金額": yen})

    for sheet in wb.worksheets:
        _neutralize_formulas(sheet)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ---- PDF ----------------------------------------------------------------------------


def _register_font() -> str:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    if FONT_NAME not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(FONT_NAME, str(FONT_PATH)))
    return FONT_NAME


def _monthly_chart(monthly: pd.DataFrame, width: float, font: str):
    from reportlab.graphics.charts.barcharts import VerticalBarChart
    from reportlab.graphics.shapes import Drawing, String
    from reportlab.lib import colors

    height = 190
    drawing = Drawing(width, height)
    chart = VerticalBarChart()
    chart.x, chart.y = 55, 40
    chart.width, chart.height = width - 70, height - 65
    chart.data = [[int(v) for v in monthly["売上金額"]]]
    chart.categoryAxis.categoryNames = list(monthly["年月"])
    chart.categoryAxis.labels.fontName = font
    chart.categoryAxis.labels.fontSize = 7
    if len(monthly) > 12:
        chart.categoryAxis.labels.angle = 45
        chart.categoryAxis.labels.boxAnchor = "ne"
    chart.valueAxis.labels.fontName = font
    chart.valueAxis.labels.fontSize = 7
    chart.valueAxis.valueMin = 0
    chart.valueAxis.labelTextFormat = lambda v: f"{v:,.0f}"
    chart.bars[0].fillColor = colors.HexColor("#2F6FB3")
    chart.bars[0].strokeColor = None
    drawing.add(chart)
    drawing.add(String(0, height - 12, "月別売上（円）", fontName=font, fontSize=9))
    return drawing


def to_pdf_report(report: ReportData) -> bytes:
    """A4縦のPDFレポート。日本語フォント（BIZ UDゴシック）を埋め込むため、閲覧環境に依存せず表示できる。"""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    font = _register_font()
    styles = {
        "title": ParagraphStyle("title", fontName=font, fontSize=16, leading=22, spaceAfter=4),
        "h2": ParagraphStyle("h2", fontName=font, fontSize=11.5, leading=16, spaceBefore=10, spaceAfter=4, textColor=colors.HexColor("#1F3B5C")),
        "body": ParagraphStyle("body", fontName=font, fontSize=8.5, leading=12),
        "small": ParagraphStyle("small", fontName=font, fontSize=7.5, leading=10, textColor=colors.HexColor("#555555")),
        "cell": ParagraphStyle("cell", fontName=font, fontSize=8, leading=10),
    }

    def p(text: str, style: str = "body") -> Paragraph:
        # Paragraph は簡易HTMLを解釈するため、データ由来の文字列は必ずエスケープする
        return Paragraph(escape(str(text)), styles[style])

    def table(rows: list[list], widths: list[float], align_right_from: int = 1) -> Table:
        t = Table(rows, colWidths=widths, repeatRows=1)
        t.setStyle(
            TableStyle(
                [
                    ("FONTNAME", (0, 0), (-1, -1), font),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8EEF7")),
                    ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#B8C4D6")),
                    ("ALIGN", (align_right_from, 1), (-1, -1), "RIGHT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ]
            )
        )
        return t

    def yen(v) -> str:
        return "—" if v is None or pd.isna(v) else f"{round(v):,}"

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm, bottomMargin=14 * mm,
        title="売上分析レポート", author="ai-sales-tool",
    )
    width = A4[0] - 30 * mm
    story: list = [
        p("売上分析レポート", "title"),
        p(f"対象期間：{report.period_label}　／　店舗：{report.store_label}　／　作成日時：{report.created_at:%Y-%m-%d %H:%M}", "small"),
        Spacer(1, 6),
        p("集計結果", "h2"),
    ]
    kpi_rows = [["指標", "値"]] + [
        [label, f"{yen(v)} 円" if kind == "yen" else f"{v:,}"] for label, v, kind in report.kpi_rows()
    ] + [["前年同期比", p(_comparison_text(report.comparison), "cell")]]
    story.append(table(kpi_rows, [width * 0.35, width * 0.65]))
    story.append(p("※平均明細金額は「総売上 ÷ 明細件数」で、1注文あたりの金額ではありません。", "small"))

    story.append(p("月別売上", "h2"))
    if len(report.monthly):
        story.append(_monthly_chart(report.monthly, width, font))
        monthly_rows = [["年月", "売上金額（円）", "販売数量", "明細件数", "前月比", "前年同月比", "注記"]] + [
            [r.年月, yen(r.売上金額), f"{r.販売数量:,}", f"{r.明細件数:,}", format_rate(r.前月比), format_rate(r.前年同月比), r.注記]
            for r in report.monthly.itertuples(index=False)
        ]
        w = width
        story.append(table(monthly_rows, [w * 0.11, w * 0.17, w * 0.12, w * 0.11, w * 0.12, w * 0.13, w * 0.24]))
    else:
        story.append(p("対象期間にデータがありません。"))

    story.append(p(f"商品別売上ランキング（上位{PDF_TOP_PRODUCTS}件）", "h2"))
    product_rows = [["順位", "商品名", "売上金額（円）", "販売数量", "構成比"]] + [
        [str(r.順位), p(r.商品名, "cell"), yen(r.売上金額), f"{r.販売数量:,}", f"{r.構成比:.1%}"]
        for r in report.products.head(PDF_TOP_PRODUCTS).itertuples(index=False)
    ]
    story.append(table(product_rows, [width * 0.08, width * 0.42, width * 0.2, width * 0.15, width * 0.15], align_right_from=2))
    if len(report.products) > PDF_TOP_PRODUCTS:
        story.append(p(f"ほか {len(report.products) - PDF_TOP_PRODUCTS} 商品（全件はExcelレポートを参照）", "small"))

    if report.stores is not None:
        story.append(p("店舗別売上", "h2"))
        store_rows = [["順位", "店舗", "売上金額（円）", "販売数量", "構成比"]] + [
            [str(r.順位), p(getattr(r, STORE), "cell"), yen(r.売上金額), f"{r.販売数量:,}", f"{r.構成比:.1%}"]
            for r in report.stores.itertuples(index=False)
        ]
        story.append(table(store_rows, [width * 0.08, width * 0.42, width * 0.2, width * 0.15, width * 0.15], align_right_from=2))

    def footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont(font, 7)
        canvas.setFillColor(colors.HexColor("#777777"))
        canvas.drawRightString(A4[0] - 15 * mm, 8 * mm, f"{doc_.page} ページ")
        canvas.drawString(15 * mm, 8 * mm, "売上分析レポート（ai-sales-tool）")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return buffer.getvalue()
