"""検証結果（エラー・警告）の共通形式。"""

from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

ERROR = "エラー"
WARNING = "警告"

ISSUE_COLUMNS = ["区分", "ファイル名", "シート", "行番号", "列", "内容"]


@dataclass(frozen=True)
class Issue:
    """1件の問題。row は元ファイルを開いたときの行番号（見出し行を含めて数える）。"""

    severity: str
    file: str
    message: str
    sheet: str | None = None
    row: int | None = None
    column: str | None = None

    @property
    def is_error(self) -> bool:
        return self.severity == ERROR

    def __str__(self) -> str:
        where = self.file
        if self.sheet:
            where += f"［{self.sheet}］"
        if self.row is not None:
            where += f" {self.row}行目"
        return f"{where}：{self.message}"


def error(file: str, message: str, **kwargs) -> Issue:
    return Issue(ERROR, file, message, **kwargs)


def warning(file: str, message: str, **kwargs) -> Issue:
    return Issue(WARNING, file, message, **kwargs)


def issues_to_frame(issues: list[Issue]) -> pd.DataFrame:
    """画面表示・ダウンロード用の表。値は文字列として扱う（Markdownとして解釈させない）。"""
    return pd.DataFrame(
        [
            [i.severity, i.file, i.sheet or "", "" if i.row is None else str(i.row), i.column or "", i.message]
            for i in issues
        ],
        columns=ISSUE_COLUMNS,
        dtype=str,
    )
