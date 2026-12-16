"""v2（salesapp）のテストで共通に使う、テスト用ファイルの作成関数。"""

from __future__ import annotations

import csv
import io
from datetime import date, datetime

import openpyxl

HEADER = ["日付", "商品名", "数量", "単価"]
# v1 の受け入れテストと同じデータ（売上合計15,500円・販売数量13・明細件数5・11月9,000円・12月6,500円）
ROWS = [
    ["2026-11-01", "商品A", 2, 1000],
    ["2026-11-02", "商品B", 3, 2000],
    ["2026-11-15", "商品A", 1, 1000],
    ["2026-12-01", "商品C", 5, 500],
    ["2026-12-03", "商品B", 2, 2000],
]


def csv_bytes(header: list[str], rows: list[list], encoding: str = "utf-8") -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow(header)
    writer.writerows(rows)
    return buf.getvalue().encode(encoding)


def xlsx_bytes(sheets: dict[str, list[list]], *, native_dates: bool = True) -> bytes:
    """{シート名: [見出し, 行, ...]} からExcelファイルを作る。日付文字列は日付セルにする。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        for row in rows:
            out = []
            for v in row:
                if native_dates and isinstance(v, str) and len(v) == 10 and v[4] == "-" and v[7] == "-":
                    try:
                        v = datetime.strptime(v, "%Y-%m-%d")
                    except ValueError:
                        pass
                out.append(v)
            ws.append(out)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def sample_xlsx(header=None, rows=None, sheet: str = "売上") -> bytes:
    return xlsx_bytes({sheet: [header or HEADER] + (rows or ROWS)})


def sample_csv(header=None, rows=None, encoding: str = "utf-8") -> bytes:
    return csv_bytes(header or HEADER, rows or ROWS, encoding)


__all__ = ["HEADER", "ROWS", "csv_bytes", "xlsx_bytes", "sample_xlsx", "sample_csv", "date"]
