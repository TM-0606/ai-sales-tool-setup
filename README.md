# ai-sales-tool：中小企業向け 売上分析・Excel業務自動化システム

[![tests](https://github.com/TM-0606/ai-sales-tool-setup/actions/workflows/test.yml/badge.svg)](https://github.com/TM-0606/ai-sales-tool-setup/actions/workflows/test.yml)



https://github.com/user-attachments/assets/d840bb64-4ddd-42e1-b847-68bcd9472658



![ダッシュボード画面：架空のサンプルデータ3ファイル（CSV2・Excel1）を読み込み、総売上・売上明細件数・販売数量・平均明細金額・注文件数・平均注文額のKPIカードと、月別売上の棒グラフ・前年同月比の折れ線を表示している](docs/images/v2/02_dashboard.jpg)

*画面は同梱の架空データ（`sample_data/v2/`）を読み込んだ状態です。実在の企業・店舗・取引とは関係ありません。*

## 1. 概要

店舗やECサイトごとにバラバラな形式で管理されている売上データ（CSV・Excel）を取り込み、**検証 → 集計・分析 → Excel／PDFレポート出力** までをブラウザ上で行うローカルWebアプリです。

- 社内様式の列名（「売上日」「品名」「販売数」「販売単価」など）を画面で標準項目に対応付けて取り込めます
- 不正データはファイル名・シート名・行番号・原因つきで一覧表示し、**1件でも不正があれば集計結果を出しません**
- 画面の数値とExcel・PDFレポートの数値は、同じ集計結果から作るため一致します
- 自分のPC（`localhost`）で動作します。AI分析は**任意機能で既定は無効**です（有効にしても、送信内容を確認して同意した場合だけ、集計値のみを送ります）

| 版 | 入口 | 内容 |
|---|---|---|
| **v2（本システム）** | `streamlit_app.py` | 本READMEの内容 |
| v1（シンプル集計版） | `app.py` | 従来のUTF-8 CSV集計アプリ。互換性のため変更せずに残しています（[docs/v1/](docs/v1/)） |

| ドキュメント | 内容 |
|---|---|
| [MANUAL.md](MANUAL.md) | 操作マニュアル（利用者向け） |
| [SPEC.md](SPEC.md) | 仕様書（入力・検証・計算・レポート・AI・テスト） |
| [docs/release-check-report-v2.md](docs/release-check-report-v2.md) | 品質確認報告書（テスト結果・性能測定・セキュリティ確認・未確認事項） |
| [sample_data/README.md](sample_data/README.md) | 架空サンプルデータの内容と期待される結果 |
| [docs/phase1-analysis.md](docs/phase1-analysis.md) | 既存コード（v1）の解析と拡張方針 |

## 2. 解決できる業務課題

| よくある課題 | このシステムでの解決 |
|---|---|
| 店舗ごと・ECごとに列名や形式が違うCSV／Excelを、毎月手作業でコピーして合算している | CSV（UTF-8／Shift_JIS）とExcel（.xlsx）を混在したまま複数アップロードし、列名マッピングで1つの表にまとめて集計 |
| 日付の書式違い・全角数字・空欄・マイナスなどの入力ミスに気づかず、誤った数字を報告してしまう | 誤りをファイル名・シート・行番号・列・原因つきで一覧表示し、直すまで集計しない |
| 同じファイルを2回取り込んで二重計上してしまう | 内容が同じファイルはエラーとして検知。同じ内容の明細行は**削除せず**警告で知らせ、利用者が判断 |
| 前月比・前年同月比・商品別・店舗別の数字を毎回Excelで作っている | ダッシュボードで期間・店舗を絞り込み、月別推移・前月比・前年同月比・商品ランキング・店舗比較を表示 |
| 会議資料用のExcel・PDFを作るのに時間がかかる | 概要・月別・ランキング・店舗別・グラフ入りのExcelと、日本語PDFをワンクリックで出力 |
| 売上データを外部のクラウドに出せない | 自分のPC上で処理。外部AIへの送信は既定で無効 |

## 3. 主な機能

**実装済み**（すべて自動テストで確認しています。範囲は「10. テスト・品質管理」）

| 区分 | 機能 |
|---|---|
| A. 取込 | 複数ファイル同時アップロード、CSVとExcel（.xlsx）の混在、Excelのシート選択（非表示シートも選択可）、CSVの文字コード（自動判定／UTF-8／Shift_JIS）、見出し行の指定、取込前プレビュー、空ファイル・壊れたファイル・拡張子偽装・マクロ付き・旧形式（.xls）・パスワード付きの検知、1ファイル50MB・100万行までのサイズ上限 |
| B. 列名マッピング | 見出しから標準項目（必須：日付・商品名・数量・単価／任意：店舗・注文ID・カテゴリ）の候補を自動提案し、画面で確認・変更。同じ見出し構成のファイルは1つの設定を共有。必須項目の未指定・同じ列の重複指定を検知 |
| C. 検証 | 不正な日付、不正な数量・単価（負数・小数・単位付き・上限超過）、必須項目の空欄、重複ファイル、重複明細（警告のみ・削除しない）、見出しの重複・列数の不一致、Excel数式インジェクションのおそれがある値（警告＋無害化）。すべてファイル名・シート・行番号・列・原因つき |
| D. ダッシュボード | 総売上（前年同期比つき）・売上明細件数・販売数量・平均明細金額、（注文IDがある場合のみ）注文件数・平均注文額、月別推移、前月比・前年同月比、商品別ランキング、（店舗がある場合のみ）店舗比較・店舗別推移、期間・店舗フィルター |
| E. レポート | Excel（概要・月別売上・商品別ランキング・店舗別・明細、Excelのネイティブグラフ付き）、PDF（A4、日本語フォント埋め込み、月別グラフ付き）。対象期間・作成日時を記載し、画面と同じ数値を出力 |
| F. 画面 | サイドバーのメニュー（データ取込／列名マッピング／データ品質／ダッシュボード／レポート出力／AI分析）、KPIカード、グラフ、スマートフォン幅での表示 |
| G. AI分析（任意） | AIを使わない「データから読み取れる事実」の自動コメント。AIを有効にした場合は、送信内容（集計値のみ、商品名・店舗名は既定で伏せ字）を画面で確認し、同意した場合だけ Claude API に送信 |

**意図的に行わないこと**

- 注文IDがないデータで「平均注文額（客単価）」を計算・表示しない（明細1行あたりの「平均明細金額」と区別します）
- データがない月・月の途中までしかない月の前月比／前年同月比を計算しない（「データなし」「月の途中まで」などと表示）
- 重複している明細を自動で削除しない（正当な同一明細の可能性があるため）
- AIに売上増減の「原因」を断定させない（データから言える事実と、確認すべき「仮説」を分けて出力させます）

## 4. スクリーンショット

すべて同梱の架空データを使用しています。

| データ取込 | 列名マッピング |
|---|---|
| ![データ取込画面：CSV2つとExcel1つを取り込み、ファイルごとに形式・文字コード・シート・行数を一覧表示している](docs/images/v2/01_import.jpg) | ![列名マッピング画面：Excelの見出し「売上日」「品名」「販売数」「販売単価」などを、標準項目の日付・商品名・数量・単価に対応付けている](docs/images/v2/05_mapping.jpg) |
| **商品別ランキング** | **店舗別比較** |
| ![商品別ランキング：売上金額の横棒グラフと、順位・売上金額・構成比の表](docs/images/v2/03_products.jpg) | ![店舗別比較：渋谷店・横浜店・オンラインストアの月別売上推移の折れ線グラフと比較表](docs/images/v2/04_stores.jpg) |
| **データ品質（エラー時）** | **レポート出力** |
| ![データ品質画面：エラー確認用CSVの6件のエラーと1件の警告を、ファイル名・行番号・列・内容つきで表示している](docs/images/v2/08_quality_errors.jpg) | ![レポート出力画面：Excel・PDFのダウンロードボタンと、明細シートを含めるかの選択](docs/images/v2/06_report.jpg) |
| **AI分析（任意）** | **スマートフォン幅** |
| ![AI分析画面：AIを使わない事実ベースの自動コメントと、AI機能が無効であることの表示](docs/images/v2/07_ai.jpg) | ![スマートフォン幅の表示：KPIカードが縦に並んでいる](docs/images/v2/09_mobile.jpg) |

## 5. デモ動画

v2（本システム）の操作動画は、このREADMEの冒頭にあります（約1分50秒・音声なし・同梱の架空データのみ使用）。

| 場面 | 内容 |
|---|---|
| ①〜③ | CSV（UTF-8・Shift_JIS）とExcelをまとめて取込 → 列名マッピング → データ品質チェック |
| ④〜⑤ | ダッシュボード（KPI・月別推移・商品別ランキング・店舗別比較）と、期間・店舗の絞り込み |
| ⑥ | Excel・PDFレポートの出力 |
| ⑦ | AI分析（任意・既定は無効）の画面と、事実ベースの自動コメント |
| ⑧ | 不正データのエラー表示（ファイル名・行番号・原因つき、集計しない） |

v1（シンプル集計版）の操作動画：

https://github.com/user-attachments/assets/846a5a43-effa-411d-a14f-b06e4d970046

## 6. 使用技術

| 区分 | 技術 |
|---|---|
| 言語 | Python 3.13 |
| 画面 | Streamlit 1.68（サイドバー・KPIカード・ダウンロード） |
| データ処理 | pandas 3.1（検証・集計をベクトル演算で一括処理） |
| Excel | openpyxl 3.1（読込は read-only モード、出力はネイティブグラフ付き）、defusedxml（XML攻撃対策） |
| PDF | reportlab 5.1、BIZ UDゴシック（SIL Open Font License、`assets/fonts/`） |
| グラフ | Altair 6.4 |
| AI（任意） | Anthropic Python SDK（Claude API）。未インストールでも他の機能は動作 |
| テスト・品質 | pytest 9.2、Streamlit AppTest（画面テスト）、pypdf（PDFの内容検証）、ruff（静的解析）、coverage |
| CI | GitHub Actions（Windows・Ubuntu × Python 3.13）、Dependabot（依存ライブラリの更新確認） |

## 7. システム構成

```mermaid
flowchart LR
    U[CSV / Excel] --> L[loader.py<br/>読込・安全性確認]
    L --> M[mapping.py<br/>列名マッピング]
    M --> V[validation.py<br/>検証・正規化]
    V -->|エラーなし| A[analytics.py<br/>KPI・月別・ランキング・店舗]
    V -->|エラーあり| Q[データ品質画面<br/>エラー一覧のみ表示]
    A --> R[reports.py<br/>ReportData]
    R --> S[画面<br/>streamlit_app.py]
    R --> X[Excelレポート]
    R --> P[PDFレポート]
    R --> I[ai_insights.py<br/>事実コメント／任意のAI]
```

| ファイル・フォルダー | 内容 |
|---|---|
| `streamlit_app.py` | v2 の画面（6ページ） |
| `salesapp/loader.py` | CSV・Excelを共通構造（見出し＋文字列の行＋元の行番号）に変換。サイズ・形式・Zip bomb・マクロなどの確認 |
| `salesapp/mapping.py` | 標準項目の定義、列名の候補提案、マッピングの検証 |
| `salesapp/validation.py` | 値の検証と型変換、重複ファイル・重複明細の検知 |
| `salesapp/pipeline.py` | 読込 → マッピング → 検証の一連の処理 |
| `salesapp/analytics.py` | KPI・月別推移（前月比・前年同月比）・ランキング・店舗比較・フィルター |
| `salesapp/charts.py` | 画面用グラフ |
| `salesapp/reports.py` | 画面・Excel・PDFで共通の集計結果（`ReportData`）と、Excel・PDF出力 |
| `salesapp/ai_insights.py` | 事実ベースのコメント、AI送信内容の作成、Claude API 呼び出し（任意） |
| `app.py` / `sales.py` | v1（シンプル集計版）。変更していません |
| `tests/` | 自動テスト（v1：133件、v2：222件） |
| `sample_data/` | 架空のサンプルデータ（v1用・v2用） |
| `scripts/generate_sample_data.py` | v2用サンプルデータの生成スクリプト（乱数の種を固定） |
| `assets/fonts/` | PDF用の日本語フォントとそのライセンス |
| `.streamlit/config.toml` | 安全設定（localhostのみ・利用統計オフ・アップロード上限）と配色 |
| `.github/` | GitHub Actions の自動テスト、Dependabot 設定 |

## 8. セットアップ

### 動作環境

| 項目 | 内容 |
|---|---|
| Python | 3.13 |
| OS | 自動テストは Windows・Ubuntu で実行する設定です。画面の手動確認は Linux（Chromium）で行いました。Windows・macOS 上での画面の手動確認は v2 では未実施です |
| ブラウザ | Microsoft Edge / Google Chrome などの最新版 |

### Windows（PowerShell）

```powershell
git clone https://github.com/TM-0606/ai-sales-tool-setup.git
cd ai-sales-tool-setup
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run streamlit_app.py
```

### macOS / Linux

```bash
git clone https://github.com/TM-0606/ai-sales-tool-setup.git
cd ai-sales-tool-setup
python3.13 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python -m streamlit run streamlit_app.py
```

「URL: http://localhost:8501」と表示されたら、ブラウザで開きます。止めるときは `Ctrl + C` を押します。v1（シンプル集計版）は `streamlit run app.py` で起動できます。

### AI分析を使う場合（任意）

AI分析は既定で無効です。使う場合だけ、次の3つを行います。APIキーはコードやファイルに書かず、環境変数で渡してください（Claude API の利用料金が発生します）。

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-ai.txt
$env:SALES_AI_ENABLED = "1"
$env:ANTHROPIC_API_KEY = "（Claude Console で発行したAPIキー）"
.\.venv\Scripts\python.exe -m streamlit run streamlit_app.py
```

| 環境変数 | 内容 |
|---|---|
| `SALES_AI_ENABLED` | `1` のときだけAI機能を有効にする（それ以外は無効） |
| `ANTHROPIC_API_KEY` | Claude API のキー |
| `SALES_AI_MODEL` | 使用モデル（省略時 `claude-opus-5-5`） |

### インターネットに公開する場合の注意（未実施）

このリポジトリは**自分のPCで使う前提**の設定です（`.streamlit/config.toml` の `server.address = "localhost"`）。Streamlit Community Cloud などで公開する場合は、この設定の変更が必要です。また、ログイン機能はないため、公開URLを知っている人は誰でも使えます。実データは使わず、架空データでのデモに限定してください。

## 9. 操作方法

1. **データ取込**：CSV／Excelをドラッグ＆ドロップします（複数可）。まず試す場合は「サンプルデータで試す」を押します。ファイルごとに文字コード・シート・見出し行を変更でき、プレビューで確認できます。
2. **列名マッピング**：自動提案された対応付け（例：売上日→日付）を確認し、違っていれば選び直します。
3. **データ品質**：エラーがあれば一覧が表示されます。元のファイルを直してアップロードし直してください。警告（重複明細など）は内容を確認し、問題なければそのまま進めます。
4. **ダッシュボード**：サイドバーで期間（全期間・最新月・直近3か月・直近12か月・年ごと・任意の期間）と店舗を絞り込みます。
5. **レポート出力**：「レポートを作成する」を押すと、Excel・PDFのダウンロードボタンが表示されます。
6. **AI分析（任意）**：AIを使わない事実ベースのコメントを表示します。AIを有効にしている場合は、送信内容を確認し、同意のチェックを入れてから実行します。

詳しい手順とエラーごとの直し方は [MANUAL.md](MANUAL.md) を参照してください。

## 10. テスト・品質管理

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-ai.txt -r requirements-dev.txt
.\.venv\Scripts\python.exe -m pytest
.\.venv\Scripts\python.exe -m ruff check .
```

| 項目 | 結果（2026-12-16、Linux / Python 3.13） |
|---|---|
| 自動テスト | **355件すべて成功**（v1の既存テスト133件は変更せずにすべて成功）。AI用ライブラリを入れない環境では 349件成功・6件スキップ（AI SDKが必要なテストのみ） |
| 静的解析（ruff） | 指摘なし（v1の既存テスト4ファイルは変更しない方針のため対象外） |
| カバレッジ | `salesapp` と `sales.py` で 96% |
| 依存ライブラリの既知の脆弱性（pip-audit） | 検出なし |

| テストファイル | 件数 | 主な内容 |
|---|---|---|
| `test_v2_loader.py` | 43 | CSV／Excel読込、文字コード、シート選択、空・破損・偽装・マクロ・旧形式・Zip bomb・XXE |
| `test_v2_mapping.py` | 15 | 列名の候補提案、必須不足・重複指定の検知 |
| `test_v2_validation.py` | 76 | 不正日付・数量・単価の境界値、空欄、重複ファイル、重複明細を削除しないこと、**CSVとExcelで同じ結果になること** |
| `test_v2_analytics.py` | 20 | 合計の厳密一致、前月比・前年同月比（データなし・月途中の扱い）、店舗・注文IDがない場合の制限 |
| `test_v2_reports.py` | 15 | Excel・PDFの数値が画面と一致、日本語が文字化けしないこと、作成日時・期間の記載 |
| `test_v2_app.py` | 30 | 画面（AppTest）：各ページ、エラー時に集計を出さない、フィルター、ページ移動後の状態保持などの回帰テスト |
| `test_v2_ai.py` | 16 | 既定で無効、同意なしでは送信しない、送信内容に明細・ファイル名が含まれない、エラー処理 |
| `test_v2_security.py` | 6 | 通信なしでの全処理、通信ライブラリ不使用、秘密情報がリポジトリにないこと、Excel数式の無害化 |
| `test_v2_performance.py` | 1 | 5万行の読込〜集計〜レポートが時間内に終わること |
| v1 の4ファイル | 133 | 既存テスト（変更なし） |

GitHub Actions では `main` への push と Pull Request のたびに、Windows・Ubuntu で ruff・pytest・カバレッジを実行する設定です（このブランチはまだ push していないため、GitHub上での実行結果は未確認です）。性能測定と確認の詳細は [docs/release-check-report-v2.md](docs/release-check-report-v2.md) にあります。

## 11. セキュリティ

| 対象 | 対策 |
|---|---|
| 外部への送信 | 読込・検証・集計・レポート出力のコードは通信ライブラリを使いません（テストで確認）。Streamlitの利用統計送信はオフ、接続は `localhost` のみ |
| AI送信 | 既定は無効。有効時も、**集計値のみ**（明細・ファイル名・注文IDは送らない、商品名・店舗名は既定で「商品1」「店舗A」に置換）を画面に表示し、同意のチェック後にだけ送信 |
| APIキー | 環境変数 `ANTHROPIC_API_KEY` からのみ読み込み。コード・設定ファイルには含めません（`.gitignore` で `.env`・`secrets.toml` を除外） |
| Excel数式インジェクション | `=` `+` `-` `@` などで始まる値は警告を表示し、出力Excelでは文字列として保存（数式として動作しない） |
| 悪意のあるExcel | XML外部実体参照（XXE）を defusedxml で拒否。Zip bomb（展開後500MB超・圧縮率200倍超）、マクロ付き、拡張子偽装、旧形式を拒否 |
| 大きすぎるファイル | 1ファイル50MB・100万行まで |
| 画面表示 | ファイル名・セルの値をMarkdownとして解釈させない（リンク・装飾の埋め込みを防止） |
| GitHub Actions | 読み取り権限のみ（`contents: read`） |
| 実データ | `sample_data/` 以外のCSV・Excelは `.gitignore` でGitの管理対象外。同梱データはすべて架空 |

**この説明の対象外**：`pip install` 時のPyPIへの接続、ブラウザやOSなど他のソフトウェアの通信、設定ファイルを変更した場合、AI機能を有効にして同意した場合の Claude API への送信（Anthropic社の規約に従います）。

## 12. 想定するカスタマイズ案件

このシステムを土台に、次のような個別対応を想定しています（いずれも**未実装**の提案内容です）。

| 案件例 | 主な作業 |
|---|---|
| 自社のPOS・ECのCSV様式に合わせた取込 | 列名の候補（同義語）の追加、固有の日付・金額形式への対応 |
| 返品・値引き・税込／税抜の扱い | マイナス数量や小数単価の許可、税区分の項目追加 |
| 粗利分析 | 原価列の追加、粗利・粗利率の集計とレポート |
| 自社書式のExcel帳票 | 既存の帳票テンプレートへの差し込み出力 |
| 定期実行 | 共有フォルダーのファイルを毎月自動で集計し、レポートを保存 |
| 社内公開 | ログイン機能、社内サーバー・クラウドへの配置 |

## 13. 今後の拡張予定

現時点では**未実装**です。

- デモURLの公開
- 大量明細（10万行超）のExcelレポート出力の高速化（現在は明細シートを省略して対応）
- 旧形式Excel（.xls）・マクロ付き（.xlsm）の読込
- 返品（マイナス数量）・小数単価への対応
- 列名マッピング設定の保存・再利用
- 担当者別・カテゴリ別の分析画面

## ライセンス

ソースコードとドキュメントは [MIT License](LICENSE)（Copyright (c) 2026 TM-0606）です。PDF用フォント BIZ UDゴシック（`assets/fonts/BIZUDGothic-Regular.ttf`）は [SIL Open Font License 1.1](assets/fonts/OFL.txt) に従います。

依存ライブラリは `pip install` で各自の環境に導入され、それぞれのライセンスが適用されます（Streamlit：Apache-2.0、pandas：BSD-3-Clause、openpyxl：MIT、defusedxml：PSF-2.0、reportlab：BSD、Altair：BSD-3-Clause、pypdf：BSD-3-Clause、pytest：MIT、anthropic：MIT）。
