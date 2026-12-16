"""CSV・Excelファイルを共通のデータ構造（RawTable）に読み込む。

RawTable は「見出し」「文字列に揃えた行」「元ファイルでの行番号」を持つ。
CSVとExcelの違い（文字コード、セルの型、シート）はここで吸収し、以降の処理
（列名マッピング・検証・集計）はファイル形式を意識しなくてよいようにする。

安全性への配慮：
- 拡張子だけでなくファイルの中身（先頭バイト）で形式を確認する
- Excel（.xlsx は ZIP 形式）は展開後のサイズを事前に確認し、Zip bomb を拒否する
- Excel の数式は実行せず、Excel が保存した計算結果の値だけを読む（data_only）
- マクロ付き（.xlsm）・旧形式（.xls）は受け付けない
"""

from __future__ import annotations

import csv
import hashlib
import io
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import PurePath

from .issues import Issue, error, warning

# ---- 制限値（大容量データ・悪意あるファイルへの配慮） ----------------------
MAX_FILE_BYTES = 50 * 1024 * 1024  # .streamlit/config.toml の maxUploadSize と合わせる
MAX_ROWS_PER_FILE = 1_000_000
MAX_XLSX_UNCOMPRESSED_BYTES = 500 * 1024 * 1024
MAX_XLSX_COMPRESSION_RATIO = 200

ENCODING_AUTO = "auto"
ENCODING_LABELS = {
    ENCODING_AUTO: "自動判定（UTF-8 → Shift_JIS）",
    "utf-8": "UTF-8",
    "cp932": "Shift_JIS（Windows／Excelの標準CSV）",
}

CSV_EXTENSIONS = {".csv"}
EXCEL_EXTENSIONS = {".xlsx"}

_ZIP_MAGIC = b"PK\x03\x04"
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # 旧形式 .xls や、パスワード付き .xlsx


@dataclass
class RawTable:
    """1ファイル（Excelは1シート）分の表。値はすべて前後の空白を除いた文字列。"""

    file_name: str
    sheet: str | None
    header: list[str]
    rows: list[list[str]]
    line_numbers: list[int]
    encoding: str | None = None

    @property
    def source_label(self) -> str:
        return f"{self.file_name}［{self.sheet}］" if self.sheet else self.file_name


@dataclass
class ReadResult:
    table: RawTable | None
    issues: list[Issue] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.table is not None and not any(i.is_error for i in self.issues)


def file_digest(data: bytes) -> str:
    """重複ファイル検知用のハッシュ値。"""
    return hashlib.sha256(data).hexdigest()


def file_kind(name: str) -> str | None:
    """拡張子から形式を判定する（"csv" / "xlsx" / None）。"""
    suffix = PurePath(name).suffix.lower()
    if suffix in CSV_EXTENSIONS:
        return "csv"
    if suffix in EXCEL_EXTENSIONS:
        return "xlsx"
    return None


def unsupported_reason(name: str) -> str:
    suffix = PurePath(name).suffix.lower()
    if suffix == ".xls":
        return "旧形式のExcel（.xls）には対応していません。Excelで「Excel ブック（*.xlsx）」として保存し直してください。"
    if suffix == ".xlsm":
        return "マクロ付きExcel（.xlsm）は安全のため受け付けません。「Excel ブック（*.xlsx）」として保存し直してください。"
    return "対応していないファイル形式です。CSV（.csv）またはExcel（.xlsx）を選択してください。"


# ---- CSV ------------------------------------------------------------------


def decode_csv(name: str, data: bytes, encoding: str = ENCODING_AUTO) -> tuple[str | None, str | None, Issue | None]:
    """バイト列を文字列に変換する。戻り値は（本文, 使った文字コード, エラー）。"""
    if data.startswith(_ZIP_MAGIC) or data.startswith(_OLE_MAGIC):
        return None, None, error(name, "CSVではなくExcelなどのファイルのようです。拡張子とファイルの中身を確認してください。")
    if b"\x00" in data[:8192]:
        return None, None, error(
            name, "文字コードを判別できません（UTF-16などの可能性があります）。UTF-8またはShift_JISのCSVで保存し直してください。"
        )
    candidates = ["utf-8-sig", "cp932"] if encoding == ENCODING_AUTO else ["utf-8-sig" if encoding == "utf-8" else encoding]
    for enc in candidates:
        try:
            return data.decode(enc), ("utf-8" if enc == "utf-8-sig" else enc), None
        except UnicodeDecodeError:
            continue
    if encoding == ENCODING_AUTO:
        message = "文字コードを判別できません。UTF-8またはShift_JISのCSVで保存し直してください。"
    else:
        message = f"文字コード「{ENCODING_LABELS.get(encoding, encoding)}」として読み込めません。文字コードの指定を確認してください。"
    return None, None, error(name, message)


def read_csv(name: str, data: bytes, encoding: str = ENCODING_AUTO, header_row: int | None = None) -> ReadResult:
    """CSVを読み込む。header_row は見出しの行番号（1始まり）。None なら最初の空でない行。"""
    if len(data) > MAX_FILE_BYTES:
        return ReadResult(None, [error(name, f"ファイルサイズが上限（{MAX_FILE_BYTES // 1024 // 1024}MB）を超えています。")])
    text, used_encoding, issue = decode_csv(name, data, encoding)
    if issue:
        return ReadResult(None, [issue])
    assert text is not None
    if not text.strip():
        return ReadResult(None, [error(name, "データがありません（空のファイルです）。")])

    # 行番号を正確に出すため、標準の csv モジュールで1行ずつ読む（引用符内の改行にも対応）
    reader = csv.reader(io.StringIO(text, newline=""), strict=True)
    header: list[str] | None = None
    rows: list[list[str]] = []
    line_numbers: list[int] = []
    issues: list[Issue] = []
    try:
        while True:
            start_line = reader.line_num + 1
            try:
                fields = next(reader)
            except StopIteration:
                break
            if header is None:
                if header_row is not None and start_line < header_row:
                    continue
                if not any(f.strip() for f in fields):
                    continue
                header = [f.strip() for f in fields]
                continue
            if not any(f.strip() for f in fields):
                continue  # 空行は無視（行番号はファイルどおりに数える）
            if len(fields) != len(header):
                issues.append(
                    error(
                        name,
                        f"列の数が見出しと一致しません（見出し{len(header)}列、この行{len(fields)}列）。"
                        "値にカンマが含まれる場合は \" で囲んでください。",
                        row=start_line,
                    )
                )
                if len(issues) >= 100:
                    issues.append(error(name, "列の数の不一致が多数あるため、以降の確認を省略しました。"))
                    break
                continue
            rows.append([f.strip() for f in fields])
            line_numbers.append(start_line)
            if len(rows) > MAX_ROWS_PER_FILE:
                return ReadResult(None, [error(name, f"行数が上限（{MAX_ROWS_PER_FILE:,}行）を超えています。ファイルを分割してください。")])
    except csv.Error as exc:
        return ReadResult(None, [error(name, f"CSVの形式が正しくありません（引用符 \" の閉じ忘れなど）：{exc}", row=reader.line_num)])

    if header is None:
        return ReadResult(None, [error(name, "データがありません（見出し行が見つかりません）。")])
    table = RawTable(name, None, header, rows, line_numbers, used_encoding)
    issues.extend(check_header(table))
    if not rows and not any(i.is_error for i in issues):
        issues.append(error(name, "データがありません（見出し行のみです）。"))
    return ReadResult(table, issues)


# ---- Excel ----------------------------------------------------------------


def _check_xlsx_container(name: str, data: bytes) -> Issue | None:
    if data.startswith(_OLE_MAGIC):
        return error(
            name,
            "パスワード付き、または旧形式（.xls）のExcelファイルのようです。パスワードを解除し「Excel ブック（*.xlsx）」として保存し直してください。",
        )
    if not data.startswith(_ZIP_MAGIC):
        return error(name, "Excel（.xlsx）ファイルとして読み込めません。ファイルが破損しているか、拡張子が正しくありません。")
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            infos = zf.infolist()
            total = sum(i.file_size for i in infos)
            names = {i.filename for i in infos}
    except zipfile.BadZipFile:
        return error(name, "Excelファイルが破損しています。Excelで開けるか確認し、保存し直してください。")
    if total > MAX_XLSX_UNCOMPRESSED_BYTES or total > max(len(data), 1) * MAX_XLSX_COMPRESSION_RATIO:
        return error(name, "展開後のサイズが大きすぎるため、安全のため読み込みを中止しました。")
    if "xl/workbook.xml" not in names:
        return error(name, "Excelブックとして必要な情報が見つかりません。ファイルが破損している可能性があります。")
    if "xl/vbaProject.bin" in names:
        return error(name, "マクロを含むファイルは安全のため受け付けません。マクロなしの .xlsx として保存し直してください。")
    return None


def _open_workbook(data: bytes):
    import openpyxl

    # read_only：大きなファイルでもメモリを抑えて読む。data_only：数式は実行せず保存済みの値だけを使う
    return openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)


def list_sheets(name: str, data: bytes) -> tuple[list[str], Issue | None]:
    """Excelのシート名一覧（表示中のシートを先に並べる）。"""
    issue = _check_xlsx_container(name, data)
    if issue:
        return [], issue
    try:
        wb = _open_workbook(data)
    except Exception:  # noqa: BLE001  破損ファイルは種類を問わず同じ案内にする
        return [], error(name, "Excelファイルを開けません。ファイルが破損している可能性があります。")
    try:
        visible = [ws.title for ws in wb.worksheets if ws.sheet_state == "visible"]
        hidden = [ws.title for ws in wb.worksheets if ws.sheet_state != "visible"]
    finally:
        wb.close()
    return visible + hidden, None


def cell_to_text(value) -> str:
    """Excelのセル値を文字列に変換する。日付は YYYY-MM-DD、整数の数値は小数点なし。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d") if value.time() == time(0) else value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        return repr(value)
    return str(value).strip()


def read_excel(name: str, data: bytes, sheet: str | None = None, header_row: int | None = None) -> ReadResult:
    """Excel（.xlsx）の1シートを読み込む。sheet が None なら先頭の表示シート。"""
    if len(data) > MAX_FILE_BYTES:
        return ReadResult(None, [error(name, f"ファイルサイズが上限（{MAX_FILE_BYTES // 1024 // 1024}MB）を超えています。")])
    issue = _check_xlsx_container(name, data)
    if issue:
        return ReadResult(None, [issue])
    try:
        wb = _open_workbook(data)
    except Exception:  # noqa: BLE001
        return ReadResult(None, [error(name, "Excelファイルを開けません。ファイルが破損している可能性があります。")])

    try:
        visible = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
        if sheet is None:
            if not visible:
                return ReadResult(None, [error(name, "表示されているシートがありません。")])
            ws = visible[0]
        elif sheet in wb.sheetnames:
            ws = wb[sheet]
        else:
            return ReadResult(None, [error(name, f"シート「{sheet}」が見つかりません。")])
        sheet_name = ws.title
        if getattr(ws, "max_row", None) is None or ws.max_row is None:
            ws.reset_dimensions()  # 一部のツールが出力したファイルはサイズ情報がないため全体を走査する

        header: list[str] | None = None
        width = 0
        rows: list[list[str]] = []
        line_numbers: list[int] = []
        issues: list[Issue] = []
        stray_rows: list[int] = []
        for row_no, values in enumerate(ws.iter_rows(values_only=True), start=1):
            texts = [cell_to_text(v) for v in values]
            if header is None:
                if header_row is not None and row_no < header_row:
                    continue
                if not any(texts):
                    continue
                # 見出しの右端（最後の空でないセル）までを表の幅とする
                width = max(i for i, t in enumerate(texts) if t) + 1
                header = texts[:width]
                continue
            if not any(texts):
                continue
            if any(texts[width:]):
                stray_rows.append(row_no)
            cells = texts[:width] + [""] * (width - len(texts[:width]))
            rows.append(cells)
            line_numbers.append(row_no)
            if len(rows) > MAX_ROWS_PER_FILE:
                return ReadResult(None, [error(name, f"行数が上限（{MAX_ROWS_PER_FILE:,}行）を超えています。ファイルを分割してください。", sheet=sheet_name)])
    except Exception:  # noqa: BLE001  シートのXMLが壊れている・安全でない内容を含む場合
        return ReadResult(None, [error(name, "シートの内容を読み込めません。ファイルが破損しているか、安全でない内容を含んでいます。")])
    finally:
        wb.close()

    if header is None:
        return ReadResult(None, [error(name, "データがありません（シートが空です）。", sheet=sheet_name)])
    if stray_rows:
        shown = "、".join(str(r) for r in stray_rows[:10]) + ("…" if len(stray_rows) > 10 else "")
        issues.append(
            warning(name, f"見出しのない列に値がある行があります（{shown}行目）。この値は集計に使いません。", sheet=sheet_name)
        )
    table = RawTable(name, sheet_name, header, rows, line_numbers)
    issues.extend(check_header(table))
    if not rows and not any(i.is_error for i in issues):
        issues.append(error(name, "データがありません（見出し行のみです）。", sheet=sheet_name))
    return ReadResult(table, issues)


# ---- 共通 -----------------------------------------------------------------


def check_header(table: RawTable) -> list[Issue]:
    """見出しの構造を確認する（重複した列名・空の列名）。"""
    issues: list[Issue] = []
    seen: dict[str, int] = {}
    for idx, col in enumerate(table.header, start=1):
        if col == "":
            has_values = any(r[idx - 1] for r in table.rows if idx - 1 < len(r))
            if has_values:
                issues.append(
                    warning(table.file_name, f"{idx}列目は見出しが空欄です。この列は列名マッピングで選択できません。", sheet=table.sheet)
                )
            continue
        if col in seen:
            issues.append(
                error(
                    table.file_name,
                    f"見出し「{col}」が{seen[col]}列目と{idx}列目に重複しています。どちらを使うか判断できないため、列名を変更してください。",
                    sheet=table.sheet,
                    column=col,
                )
            )
        else:
            seen[col] = idx
    return issues


def read_file(
    name: str,
    data: bytes,
    *,
    encoding: str = ENCODING_AUTO,
    sheet: str | None = None,
    header_row: int | None = None,
) -> ReadResult:
    """拡張子に応じて CSV / Excel を読み込む。"""
    if not data:
        return ReadResult(None, [error(name, "データがありません（0バイトのファイルです）。")])
    kind = file_kind(name)
    if kind == "csv":
        return read_csv(name, data, encoding=encoding, header_row=header_row)
    if kind == "xlsx":
        return read_excel(name, data, sheet=sheet, header_row=header_row)
    return ReadResult(None, [error(name, unsupported_reason(name))])
