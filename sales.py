"""売上CSVの読み込み・検証・集計・Excel出力（仕様書 SPEC.md に対応）。

画面（app.py）から分離し、pytest で単体テストできるようにしている。
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from datetime import date, datetime

import pandas as pd

REQUIRED_COLUMNS = ["日付", "商品名", "数量", "単価"]
DETAIL_COLUMNS = ["ファイル名", "日付", "商品名", "数量", "単価", "売上金額"]

_DATE_PATTERN = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
_INT_PATTERN = re.compile(r"[0-9]+")


@dataclass
class LoadResult:
    """読み込み結果。errors が空のときだけ details が有効。"""

    details: pd.DataFrame | None
    errors: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors


@dataclass(frozen=True)
class Summary:
    total_sales: int
    total_quantity: int
    row_count: int


def _is_valid_date(value: str) -> bool:
    if not _DATE_PATTERN.fullmatch(value):
        return False
    try:
        datetime.strptime(value, "%Y-%m-%d")
    except ValueError:
        return False
    return True


def _is_non_negative_int(value: str) -> bool:
    return bool(_INT_PATTERN.fullmatch(value))


def _read_one(name: str, data: bytes) -> tuple[pd.DataFrame | None, list[str]]:
    """1ファイルを読み込んで検証する。戻り値は（明細, エラー一覧）。"""
    # E1: 文字コード
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return None, [f"{name}：文字コードがUTF-8ではありません。UTF-8で保存し直してください。"]

    # E2: 空ファイル
    if not text.strip():
        return None, [f"{name}：データがありません。"]

    # E8: CSV形式（行番号を正確に出すため、標準のcsvモジュールで1行ずつ読む）
    reader = csv.reader(io.StringIO(text, newline=""), strict=True)
    header: list[str] | None = None
    rows: list[list[str]] = []
    line_numbers: list[int] = []
    try:
        while True:
            start_line = reader.line_num + 1
            try:
                fields = next(reader)
            except StopIteration:
                break
            if not any(f.strip() for f in fields):
                continue  # 空行は無視
            if header is None:
                header = [f.strip() for f in fields]
                continue
            if len(fields) != len(header):
                return None, [
                    f"{name} {start_line}行目：CSVの形式が正しくありません"
                    f"（列の数が見出しと一致しません：見出し{len(header)}列、この行{len(fields)}列）。"
                ]
            rows.append([f.strip() for f in fields])
            line_numbers.append(start_line)
    except csv.Error:
        return None, [f"{name}：CSVの形式が正しくありません。"]

    if header is None:
        return None, [f"{name}：データがありません。"]

    # E3: 必須列
    missing = [c for c in REQUIRED_COLUMNS if c not in header]
    if missing:
        return None, [f"{name}：必須列がありません（{'、'.join(missing)}）。"]

    # E2: 見出しのみ
    if not rows:
        return None, [f"{name}：データがありません。"]

    positions = [header.index(c) for c in REQUIRED_COLUMNS]
    df = pd.DataFrame(
        [[row[p] for p in positions] for row in rows],
        columns=REQUIRED_COLUMNS,
        index=line_numbers,
        dtype=str,
    )

    errors: list[str] = []
    for line_no, row in df.iterrows():
        prefix = f"{name} {line_no}行目："
        if not _is_valid_date(row["日付"]):
            errors.append(
                f"{prefix}日付「{row['日付']}」が不正です。YYYY-MM-DD形式の実在する日付を入力してください。"
            )
        if row["商品名"] == "":
            errors.append(f"{prefix}商品名が空欄です。")
        for col in ("数量", "単価"):
            if not _is_non_negative_int(row[col]):
                errors.append(f"{prefix}{col}「{row[col]}」が不正です。0以上の整数を入力してください。")

    if errors:
        return None, errors

    details = pd.DataFrame(
        {
            "ファイル名": name,
            "日付": df["日付"],
            "商品名": df["商品名"],
            # Pythonのintで計算し、桁の大きな値でもあふれや誤差が出ないようにする
            "数量": df["数量"].map(int),
            "単価": df["単価"].map(int),
        }
    )
    details["売上金額"] = [q * p for q, p in zip(details["数量"], details["単価"])]
    return details.reset_index(drop=True), []


def load_files(files: list[tuple[str, bytes]]) -> LoadResult:
    """複数のCSV（ファイル名, 中身）を読み込み、1つの明細表にまとめる。

    1件でも不正があれば details は None になる（不完全な集計を防ぐため）。
    """
    if not files:
        return LoadResult(details=None, errors=["CSVファイルが選択されていません。"])

    frames: list[pd.DataFrame] = []
    errors: list[str] = []
    for name, data in files:
        frame, file_errors = _read_one(name, data)
        errors.extend(file_errors)
        if frame is not None:
            frames.append(frame)

    if errors:
        return LoadResult(details=None, errors=errors)
    return LoadResult(details=pd.concat(frames, ignore_index=True)[DETAIL_COLUMNS])


def summarize(details: pd.DataFrame) -> Summary:
    """売上合計・販売数量・明細件数。"""
    return Summary(
        total_sales=int(details["売上金額"].sum()),
        total_quantity=int(details["数量"].sum()),
        row_count=len(details),
    )


def monthly_sales(details: pd.DataFrame) -> pd.DataFrame:
    """年月（YYYY-MM）ごとの売上金額（古い順）。"""
    return (
        details.assign(年月=details["日付"].str[:7])
        .groupby("年月", as_index=False)["売上金額"]
        .sum()
        .sort_values("年月", ignore_index=True)
    )


def excel_filename(today: date | None = None) -> str:
    return f"売上集計_{(today or date.today()):%Y%m%d}.xlsx"


def to_excel(details: pd.DataFrame) -> bytes:
    """集計・月別売上・明細の3シートのExcelファイルを作る。"""
    summary = summarize(details)
    summary_sheet = pd.DataFrame(
        {
            "項目": ["売上合計", "販売数量", "明細件数"],
            "値": [summary.total_sales, summary.total_quantity, summary.row_count],
        }
    )
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary_sheet.to_excel(writer, sheet_name="集計", index=False)
        monthly_sales(details).to_excel(writer, sheet_name="月別売上", index=False)
        details.to_excel(writer, sheet_name="明細", index=False)
        for sheet in writer.book.worksheets:
            _neutralize_formulas(sheet)
    return buffer.getvalue()


# Excelや表計算ソフトが数式の始まりとして解釈しうる先頭文字（全角も念のため含める）
_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r", "＝", "＋", "－", "＠")


def _neutralize_formulas(sheet) -> None:
    """数式インジェクション対策：文字列セルを必ず「文字列」として保存する。

    openpyxl は「=」で始まる文字列を数式として保存してしまうため、商品名やファイル名に
    「=HYPERLINK(...)」などが含まれていると、Excelで開いたときに数式として動いてしまう。
    このアプリが出力するのは値だけで数式は1つもないので、すべて文字列型に戻す。
    さらに危険な先頭文字を持つセルには「文字列として扱う」印（quotePrefix）を付け、
    Excelで編集し直したときやCSVに保存し直したときにも数式化しにくくする。
    値そのもの（表示される文字）は変更しない。
    """
    for row in sheet.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"
                if cell.value.startswith(_FORMULA_PREFIXES):
                    cell.quotePrefix = True
