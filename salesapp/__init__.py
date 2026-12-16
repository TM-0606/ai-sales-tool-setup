"""売上分析・Excel業務自動化システム（v2）のコア処理。

画面（streamlit_app.py）から分離し、すべて pytest で単体テストできるようにしている。

処理の流れ：
    loader（CSV/Excel → RawTable） → mapping（社内列名 → 標準項目）
    → validation（検証・正規化 → 明細DataFrame） → analytics（集計）
    → reports（Excel/PDF） / ai_insights（任意のAIコメント）
"""

__version__ = "2.0.0"
