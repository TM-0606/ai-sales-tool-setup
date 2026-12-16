"""読込 → 列名マッピング → 検証 をまとめて行う入口。画面とテストの両方から使う。"""

from __future__ import annotations

from dataclasses import dataclass, field

from .issues import Issue
from .loader import ENCODING_AUTO, RawTable, read_file
from .mapping import Mapping, header_signature, suggest_mapping
from .validation import Dataset, build_dataset, detect_duplicate_files


@dataclass
class FileOptions:
    """ファイルごとの読込設定。"""

    encoding: str = ENCODING_AUTO
    sheet: str | None = None
    header_row: int | None = None


@dataclass
class ReadAllResult:
    tables: list[RawTable] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)

    @property
    def signatures(self) -> list[tuple[str, ...]]:
        """列の並びが同じファイルをまとめた「様式」の一覧（出現順）。"""
        seen: list[tuple[str, ...]] = []
        for t in self.tables:
            sig = header_signature(t.header)
            if sig not in seen:
                seen.append(sig)
        return seen


def read_all(files: list[tuple[str, bytes]], options: dict[str, FileOptions] | None = None) -> ReadAllResult:
    """全ファイルを読み込む。重複ファイルの検知もここで行う。"""
    options = options or {}
    result = ReadAllResult(issues=detect_duplicate_files(files))
    for name, data in files:
        opt = options.get(name, FileOptions())
        read = read_file(name, data, encoding=opt.encoding, sheet=opt.sheet, header_row=opt.header_row)
        result.issues.extend(read.issues)
        if read.table is not None and read.ok:
            result.tables.append(read.table)
    return result


def resolve_mapping(table: RawTable, mappings: dict[tuple[str, ...], Mapping] | None) -> Mapping:
    """様式ごとに指定されたマッピング。指定がなければ自動提案を使う。"""
    return (mappings or {}).get(header_signature(table.header)) or suggest_mapping(table.header)


def dataset_from_read(read: ReadAllResult, mappings: dict[tuple[str, ...], Mapping] | None = None) -> Dataset:
    """読込結果を検証し、Dataset を作る。読込段階のエラーがあれば集計はしない。"""
    sources = [(t, resolve_mapping(t, mappings)) for t in read.tables]
    if not sources:
        return build_dataset([], read.issues)
    dataset = build_dataset(sources, read.issues)
    if any(i.is_error for i in read.issues):
        # 読めたファイルの検証結果はまとめて表示するが、集計結果は返さない
        return Dataset(None, dataset.issues, dataset.optional_fields)
    return dataset


def load_dataset(
    files: list[tuple[str, bytes]],
    mappings: dict[tuple[str, ...], Mapping] | None = None,
    options: dict[str, FileOptions] | None = None,
) -> Dataset:
    """ファイルを読み込み、検証済みの Dataset を返す。

    mappings は「列の並び（様式）→ マッピング」。指定がない様式は自動提案を使う。
    """
    return dataset_from_read(read_all(files, options), mappings)
