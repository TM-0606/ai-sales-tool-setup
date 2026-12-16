"""v2 列名マッピング（salesapp.mapping）のテスト。"""

import pytest

from salesapp.mapping import normalize_name, suggest_mapping, validate_mapping


def test_typical_japanese_business_headers():
    mapping = suggest_mapping(["売上日", "品名", "販売数", "販売単価", "店舗名", "伝票番号", "備考"])
    assert mapping == {
        "日付": "売上日",
        "商品名": "品名",
        "数量": "販売数",
        "単価": "販売単価",
        "店舗": "店舗名",
        "注文ID": "伝票番号",
        "カテゴリ": None,
    }


def test_standard_headers_map_to_themselves():
    mapping = suggest_mapping(["日付", "商品名", "数量", "単価"])
    assert [mapping[k] for k in ["日付", "商品名", "数量", "単価"]] == ["日付", "商品名", "数量", "単価"]
    assert mapping["店舗"] is None


@pytest.mark.parametrize(
    "header, field, expected",
    [
        (["単価（円）"], "単価", "単価（円）"),
        (["Unit_Price"], "単価", "Unit_Price"),
        (["ＤＡＴＥ"], "日付", "ＤＡＴＥ"),
        (["注文No."], "注文ID", "注文No."),
        ([" 商品 名 "], "商品名", " 商品 名 "),
    ],
)
def test_notation_variants(header, field, expected):
    assert suggest_mapping(header)[field] == expected


def test_a_column_is_never_suggested_twice():
    # 「価格」だけがある場合、単価に割り当てたら他の項目には割り当てない
    mapping = suggest_mapping(["日付", "商品", "数量", "価格"])
    values = [v for v in mapping.values() if v]
    assert len(values) == len(set(values))


def test_preferred_synonym_wins():
    assert suggest_mapping(["価格", "単価"])["単価"] == "単価"


def test_unknown_headers_are_not_guessed():
    mapping = suggest_mapping(["列1", "列2", "メモ"])
    assert all(v is None for v in mapping.values())


def test_normalize_name():
    assert normalize_name("単価（円）") == "単価"
    assert normalize_name("Order_ID") == "orderid"
    assert normalize_name("円") == "円"


# ---- validate_mapping ------------------------------------------------------


HEADER = ["売上日", "品名", "販売数", "販売単価"]


def test_valid_mapping_has_no_problems():
    assert validate_mapping(suggest_mapping(HEADER), HEADER) == []


def test_missing_required_fields():
    problems = validate_mapping({"日付": "売上日", "商品名": None, "数量": "販売数", "単価": None}, HEADER)
    assert problems == ["必須項目の列が選ばれていません：商品名、単価"]


def test_duplicate_mapping_is_detected():
    problems = validate_mapping({"日付": "売上日", "商品名": "品名", "数量": "販売数", "単価": "販売数"}, HEADER)
    assert problems == ["列「販売数」が複数の項目（数量、単価）に割り当てられています。1つの列は1項目にだけ割り当ててください。"]


def test_column_not_in_file():
    problems = validate_mapping({"日付": "売上日", "商品名": "品名", "数量": "販売数", "単価": "価格"}, HEADER)
    assert problems == ["列「価格」がファイルにありません。"]
