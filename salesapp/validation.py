"""データ検証と正規化：RawTable ＋ 列名マッピング → 標準形式の明細 DataFrame。

方針
- エラー（不正な日付・数量・単価、必須項目の空欄など）が1件でもあれば集計しない
  （v1 と同じ「不完全な数字を出さない」方針）。
- 警告（重複明細、数式として解釈されうる文字列など）は集計を止めないが、画面に表示する。
- 重複明細は自動で削除しない。同じ日に同じ商品を同じ数だけ売ることは実際にあるため、
  判断は利用者に委ねる。
- 大量データに備え、検証は行ごとのループではなく pandas でまとめて行う。
"""

from __future__ import annotations

from dataclasses import dataclass, field

import pandas as pd

from .issues import Issue, error, warning
from .loader import RawTable, file_digest
from .mapping import CATEGORY, DATE, OPTIONAL_KEYS, ORDER_ID, PRICE, PRODUCT, QUANTITY, STORE, Mapping, validate_mapping

# 数量 × 単価 が 64bit 整数（約922京）に必ず収まる上限。現実の売上データでは十分な大きさ
QUANTITY_MAX = 99_999_999
PRICE_MAX = 9_999_999_999
_INT64_MAX = 2**63 - 1

MAX_ISSUES_PER_CHECK = 200  # 1ファイル・1種類の誤りあたりの表示上限（大量エラー時の画面負荷対策）
MAX_DUPLICATE_GROUPS = 200

BASE_COLUMNS = ["ファイル名", "シート", "行番号", "日付", "商品名", "数量", "単価", "売上金額"]

_DATE_RE = r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$"
_INT_RE = r"^(?:\d+|\d{1,3}(?:,\d{3})+)$"
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r", "＝", "＋", "－", "＠")


@dataclass
class Dataset:
    """検証済みの明細。details は errors がないときだけ有効。"""

    details: pd.DataFrame | None
    issues: list[Issue] = field(default_factory=list)
    optional_fields: tuple[str, ...] = ()

    @property
    def errors(self) -> list[Issue]:
        return [i for i in self.issues if i.is_error]

    @property
    def warnings(self) -> list[Issue]:
        return [i for i in self.issues if not i.is_error]

    @property
    def ok(self) -> bool:
        return self.details is not None and not self.errors

    def has(self, key: str) -> bool:
        return key in self.optional_fields


def _capped(issues: list[Issue], total: int, file: str, sheet: str | None, what: str) -> list[Issue]:
    if total > len(issues):
        issues.append(error(file, f"{what}がほかに {total - len(issues):,} 件あります（表示を省略しました）。", sheet=sheet))
    return issues


def _row_issues(mask: pd.Series, frame: pd.DataFrame, make, file: str, sheet: str | None, what: str) -> list[Issue]:
    """mask が True の行それぞれについて Issue を作る（上限つき）。"""
    hits = frame.loc[mask]
    shown = hits.head(MAX_ISSUES_PER_CHECK)
    issues = [make(row) for row in shown.itertuples(index=False)]
    return _capped(issues, len(hits), file, sheet, what)


def parse_dates(values: pd.Series) -> pd.Series:
    """日付文字列を日付に変換する。受け付けない値は NaT。

    受け付ける形式：YYYY-MM-DD、YYYY/MM/DD、YYYY.MM.DD（月日は1桁も可）、末尾の時刻は無視。
    年は1900〜2100年。和暦・月日年の順・Excelのシリアル値（45962 など）は受け付けない。
    """
    parts = values.str.extract(_DATE_RE)
    nums = parts.apply(pd.to_numeric, errors="coerce")
    year_ok = nums[0].between(1900, 2100)
    dates = pd.to_datetime(
        pd.DataFrame({"year": nums[0].where(year_ok), "month": nums[1], "day": nums[2]}),
        errors="coerce",
    )
    return dates


def parse_ints(values: pd.Series, maximum: int) -> pd.Series:
    """0以上の整数（3桁区切りのカンマ可）を数値に変換する。受け付けない値・上限超えは NA。"""
    ok = values.str.fullmatch(_INT_RE).fillna(False)
    digits = values.where(ok).str.replace(",", "", regex=False)
    too_long = digits.str.len() > len(str(maximum))
    digits = digits.mask(too_long.fillna(False))
    nums = pd.to_numeric(digits, errors="coerce").astype("Int64")
    return nums.where(nums <= maximum)


def normalize_table(table: RawTable, mapping: Mapping, optional_fields: tuple[str, ...]) -> tuple[pd.DataFrame | None, list[Issue]]:
    """1つの表を検証し、標準形式の明細にする。"""
    file, sheet = table.file_name, table.sheet
    problems = validate_mapping(mapping, table.header)
    if problems:
        return None, [error(file, f"列名マッピング：{p}", sheet=sheet) for p in problems]

    positions = {key: table.header.index(col) for key, col in mapping.items() if col}
    raw = pd.DataFrame(
        {key: [r[pos] for r in table.rows] for key, pos in positions.items()},
        dtype=str,
    )
    raw["行番号"] = table.line_numbers
    issues: list[Issue] = []

    def col_name(key: str) -> str:
        return mapping[key] or key

    # ---- 日付 -------------------------------------------------------------
    dates = parse_dates(raw[DATE])
    blank = raw[DATE] == ""
    issues += _row_issues(
        blank, raw, lambda r: error(file, "日付が空欄です。", sheet=sheet, row=r.行番号, column=col_name(DATE)), file, sheet, "日付の空欄"
    )
    bad = dates.isna() & ~blank
    issues += _row_issues(
        bad,
        raw.assign(入力値=raw[DATE]),
        lambda r: error(
            file,
            f"日付「{r.入力値}」が不正です。2026-11-01 や 2026/11/01 の形式で、実在する日付を入力してください。",
            sheet=sheet,
            row=r.行番号,
            column=col_name(DATE),
        ),
        file,
        sheet,
        "不正な日付",
    )

    # ---- 商品名 ------------------------------------------------------------
    issues += _row_issues(
        raw[PRODUCT] == "",
        raw,
        lambda r: error(file, "商品名が空欄です。", sheet=sheet, row=r.行番号, column=col_name(PRODUCT)),
        file,
        sheet,
        "商品名の空欄",
    )

    # ---- 数量・単価 ----------------------------------------------------------
    numbers: dict[str, pd.Series] = {}
    for key, maximum in ((QUANTITY, QUANTITY_MAX), (PRICE, PRICE_MAX)):
        parsed = parse_ints(raw[key], maximum)
        numbers[key] = parsed
        blank = raw[key] == ""
        issues += _row_issues(
            blank,
            raw,
            lambda r, key=key: error(file, f"{key}が空欄です。", sheet=sheet, row=r.行番号, column=col_name(key)),
            file,
            sheet,
            f"{key}の空欄",
        )
        bad = parsed.isna() & ~blank
        issues += _row_issues(
            bad,
            raw.assign(入力値=raw[key]),
            lambda r, key=key, maximum=maximum: error(
                file,
                f"{key}「{r.入力値}」が不正です。0以上 {maximum:,} 以下の整数（半角数字）を入力してください。"
                "マイナス・小数・単位（個・円など）は使えません。",
                sheet=sheet,
                row=r.行番号,
                column=col_name(key),
            ),
            file,
            sheet,
            f"不正な{key}",
        )

    # ---- 任意項目 ------------------------------------------------------------
    for key in OPTIONAL_KEYS:
        if key in raw and key in optional_fields:
            blank = raw[key] == ""
            if blank.any():
                rows = raw.loc[blank, "行番号"].tolist()
                shown = "、".join(map(str, rows[:10])) + ("…" if len(rows) > 10 else "")
                issues.append(
                    warning(
                        file,
                        f"{key}が空欄の行が {len(rows):,} 件あります（{shown}行目）。「（未設定）」として集計します。",
                        sheet=sheet,
                        column=col_name(key),
                    )
                )

    # ---- 数式として解釈されうる文字列（Excel数式インジェクション） ----------------
    for key in (PRODUCT, STORE, ORDER_ID, CATEGORY):
        if key in raw:
            risky = raw[key].str.startswith(FORMULA_PREFIXES) & (raw[key] != "")
            if key != PRODUCT and key not in optional_fields:
                continue
            hits = raw.loc[risky]
            for r in hits.head(20).itertuples(index=False):
                issues.append(
                    warning(
                        file,
                        f"{key}「{getattr(r, key)}」は「=」「+」「-」「@」などで始まり、Excelで数式として扱われるおそれがあります。"
                        "出力するExcelでは文字列として保存し、数式としては動作させません。",
                        sheet=sheet,
                        row=r.行番号,
                        column=col_name(key),
                    )
                )
            if len(hits) > 20:
                issues.append(warning(file, f"数式として扱われうる{key}がほかに {len(hits) - 20:,} 件あります。", sheet=sheet))

    if any(i.is_error for i in issues):
        return None, issues

    details = pd.DataFrame(
        {
            "ファイル名": file,
            "シート": sheet or "",
            "行番号": raw["行番号"].astype("int64"),
            "日付": dates.dt.normalize(),
            "商品名": raw[PRODUCT],
            "数量": numbers[QUANTITY].astype("int64"),
            "単価": numbers[PRICE].astype("int64"),
        }
    )
    details["売上金額"] = details["数量"] * details["単価"]  # 上限設定により int64 に必ず収まる
    for key in optional_fields:
        details[key] = raw[key].replace("", "（未設定）") if key in raw else "（未設定）"
    return details, issues


def detect_duplicate_files(files: list[tuple[str, bytes]]) -> list[Issue]:
    """内容が完全に同じファイルを検知する（二重計上の防止）。"""
    seen: dict[str, str] = {}
    issues: list[Issue] = []
    for name, data in files:
        digest = file_digest(data)
        if digest in seen:
            issues.append(
                error(name, f"「{seen[digest]}」と内容がまったく同じファイルです。二重に集計されるのを防ぐため、どちらか一方を外してください。")
            )
        else:
            seen[digest] = name
    return issues


def _location(row) -> str:
    sheet = f"［{row.シート}］" if row.シート else ""
    return f"{row.ファイル名}{sheet} {row.行番号}行目"


def detect_duplicate_rows(details: pd.DataFrame, optional_fields: tuple[str, ...]) -> list[Issue]:
    """内容が同じ明細を検知する（警告のみ。削除はしない）。"""
    keys = ["日付", "商品名", "数量", "単価", *optional_fields]
    dup = details.duplicated(subset=keys, keep=False)
    if not dup.any():
        return []
    issues: list[Issue] = []
    groups = details.loc[dup].groupby(keys, sort=False, dropna=False)
    total_groups = groups.ngroups
    for count, (_, group) in enumerate(groups):
        if count >= MAX_DUPLICATE_GROUPS:
            break
        first = next(group.itertuples(index=False))
        others = [_location(r) for r in group.itertuples(index=False)][1:]
        shown = "、".join(others[:5]) + (f" ほか{len(others) - 5}件" if len(others) > 5 else "")
        issues.append(
            warning(
                first.ファイル名,
                f"同じ内容の明細（{first.日付:%Y-%m-%d}・{first.商品名}・数量{first.数量}・単価{first.単価:,}）が "
                f"{len(group)} 件あります（ほかの場所：{shown}）。"
                "正当な取引であればそのままで問題ありません。二重入力の場合は元データを修正してください（自動では削除しません）。",
                sheet=first.シート or None,
                row=int(first.行番号),
            )
        )
    if total_groups > MAX_DUPLICATE_GROUPS:
        issues.append(warning("（全体）", f"重複明細のグループがほかに {total_groups - MAX_DUPLICATE_GROUPS:,} 件あります。"))
    return issues


def build_dataset(sources: list[tuple[RawTable, Mapping]], extra_issues: list[Issue] | None = None) -> Dataset:
    """複数の表を検証してまとめる。

    任意項目（店舗・注文ID・カテゴリ）は、すべての表で列が割り当てられているときだけ使う。
    一部の表にしかない場合に、ない表の分を「未設定」として比較すると誤解を招くため。
    """
    issues: list[Issue] = list(extra_issues or [])
    if not sources:
        return Dataset(None, issues + [error("（全体）", "読み込めるファイルがありません。")])

    optional: list[str] = []
    for key in OPTIONAL_KEYS:
        mapped = [bool(m.get(key)) for _, m in sources]
        if all(mapped):
            optional.append(key)
        elif any(mapped):
            missing = [t.source_label for t, m in sources if not m.get(key)]
            issues.append(
                warning(
                    "（全体）",
                    f"「{key}」の列が一部のファイルにしかありません（ない：{'、'.join(missing[:5])}）。"
                    f"誤解を避けるため、{key}を使う分析は行いません。",
                )
            )
    optional_fields = tuple(optional)

    frames: list[pd.DataFrame] = []
    for table, mapping in sources:
        frame, table_issues = normalize_table(table, mapping, optional_fields)
        issues += table_issues
        if frame is not None:
            frames.append(frame)

    if any(i.is_error for i in issues) or not frames:
        return Dataset(None, issues, optional_fields)

    details = pd.concat(frames, ignore_index=True)
    if sum(int(v) for v in details["売上金額"].to_numpy()) > _INT64_MAX:
        issues.append(error("（全体）", "売上金額の合計が大きすぎるため、正確に計算できません。データを分けて集計してください。"))
        return Dataset(None, issues, optional_fields)

    issues += detect_duplicate_rows(details, optional_fields)
    return Dataset(details[BASE_COLUMNS + list(optional_fields)], issues, optional_fields)
