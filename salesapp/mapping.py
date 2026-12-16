"""列名マッピング：企業ごとに異なる列名を、このシステムの標準項目に対応付ける。

例：「売上日」→「日付」、「品名」→「商品名」、「販売数」→「数量」、「販売単価」→「単価」

- suggest_mapping：見出しから対応候補を自動提案する（利用者が画面で確認・変更する前提）
- validate_mapping：必須項目の不足・同じ列の重複指定・存在しない列を検知する
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

DATE = "日付"
PRODUCT = "商品名"
QUANTITY = "数量"
PRICE = "単価"
STORE = "店舗"
ORDER_ID = "注文ID"
CATEGORY = "カテゴリ"


@dataclass(frozen=True)
class StandardField:
    key: str
    required: bool
    description: str
    synonyms: tuple[str, ...]


STANDARD_FIELDS: tuple[StandardField, ...] = (
    StandardField(
        DATE, True, "売上の日付（例：2026-11-01、2026/11/01、Excelの日付セル）",
        ("日付", "売上日", "販売日", "取引日", "注文日", "受注日", "伝票日付", "計上日", "年月日",
         "date", "salesdate", "orderdate", "transactiondate"),
    ),
    StandardField(
        PRODUCT, True, "商品名・品名",
        ("商品名", "品名", "商品", "品目", "製品名", "製品", "アイテム", "商品名称", "品名称",
         "item", "itemname", "product", "productname"),
    ),
    StandardField(
        QUANTITY, True, "販売数量（0以上の整数）",
        ("数量", "販売数", "販売数量", "売上数量", "個数", "数", "点数", "qty", "quantity"),
    ),
    StandardField(
        PRICE, True, "販売単価（0以上の整数、円）",
        ("単価", "販売単価", "売価", "価格", "売単価", "単価円", "unitprice", "price"),
    ),
    StandardField(
        STORE, False, "店舗・拠点（あると店舗別比較ができます）",
        ("店舗", "店舗名", "店名", "支店", "支店名", "拠点", "拠点名", "販売店", "営業所", "store", "storename", "shop", "branch"),
    ),
    StandardField(
        ORDER_ID, False, "注文ID・伝票番号（あると注文件数・平均注文額を計算できます）",
        ("注文id", "注文番号", "注文no", "伝票番号", "伝票no", "受注番号", "レシート番号", "取引id", "orderid", "orderno", "ordernumber"),
    ),
    StandardField(
        CATEGORY, False, "商品カテゴリ・分類",
        ("カテゴリ", "カテゴリー", "分類", "商品分類", "商品カテゴリ", "部門", "category"),
    ),
)

FIELD_KEYS = tuple(f.key for f in STANDARD_FIELDS)
REQUIRED_KEYS = tuple(f.key for f in STANDARD_FIELDS if f.required)
OPTIONAL_KEYS = tuple(f.key for f in STANDARD_FIELDS if not f.required)

Mapping = dict[str, str | None]  # 標準項目 → 元ファイルの列名（未選択は None）

_SYMBOLS = re.compile(r"[\s_\-・()\[\]【】「」:/.#№]")


def normalize_name(name: str) -> str:
    """表記ゆれを吸収した比較用の列名（全角→半角、小文字化、空白・記号・末尾の「円」を除去）。"""
    text = _SYMBOLS.sub("", unicodedata.normalize("NFKC", name).lower())
    return text[:-1] if text.endswith("円") and len(text) > 1 else text


def suggest_mapping(header: list[str]) -> Mapping:
    """見出しから対応候補を提案する。1つの列は1項目にしか割り当てない。"""
    normalized = [(col, normalize_name(col)) for col in header if col]
    used: set[str] = set()
    mapping: Mapping = {}
    for f in STANDARD_FIELDS:
        synonyms = [normalize_name(s) for s in f.synonyms]
        chosen = None
        # 同義語リストの先頭ほど優先する（例：「単価」があれば「価格」より優先）
        for syn in synonyms:
            for col, norm in normalized:
                if col not in used and norm == syn:
                    chosen = col
                    break
            if chosen:
                break
        mapping[f.key] = chosen
        if chosen:
            used.add(chosen)
    return mapping


def validate_mapping(mapping: Mapping, header: list[str]) -> list[str]:
    """マッピングの問題点を日本語の文で返す（空なら問題なし）。"""
    problems: list[str] = []
    missing = [k for k in REQUIRED_KEYS if not mapping.get(k)]
    if missing:
        problems.append(f"必須項目の列が選ばれていません：{'、'.join(missing)}")
    unknown = [c for c in mapping.values() if c and c not in header]
    for col in unknown:
        problems.append(f"列「{col}」がファイルにありません。")
    reverse: dict[str, list[str]] = {}
    for key, col in mapping.items():
        if col:
            reverse.setdefault(col, []).append(key)
    for col, keys in reverse.items():
        if len(keys) > 1:
            problems.append(f"列「{col}」が複数の項目（{'、'.join(keys)}）に割り当てられています。1つの列は1項目にだけ割り当ててください。")
    return problems


def header_signature(header: list[str]) -> tuple[str, ...]:
    """同じ様式のファイルをまとめるためのキー（列名の並び）。"""
    return tuple(header)
