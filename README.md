# BookAutoSystem - 書店業務自動化システム

Outlookの受注メール読取から仕入先決定・発注メール送信までを自動化する、書店向け業務自動化システム。

## システム概要

```
Outlook受信 → メール解析 → 商品コード抽出 → 自家在庫照合
    → 各書店サイトをスクレイピング → 在庫判定
    → 仕入先振り分け → 保留管理
    → 閾値到達で再スクレイピング → 自動メール送信
    → 処理台帳・仕入台帳をExcel出力
```

**設計方針:**
- Python本体 + SQLite（正本）+ Excel（閲覧用出力）
- 24時間Windows常駐、Outlook連携
- HTMLパターン変更に強い抽出設計（候補テキスト構造化 + 再マッピング）
- エラーで止めずスキップして継続

**今回スコープ外:** ECサイトへのログイン・カート投入・注文確定（完全自動発注）

---

## 動作環境

| 項目 | 要件 |
|---|---|
| OS | Windows 10 / 11 / Server 2019以上 |
| Python | 3.11以上 |
| Outlook | デスクトップ版（起動状態であること） |
| ブラウザ | Playwright Chromium（自動インストール） |

---

## セットアップ手順

### 1. リポジトリ取得

```bash
git clone <repository-url>
cd project
```

### 2. 仮想環境の作成と有効化

```bash
python -m venv .venv

# Windows
.venv\Scripts\activate

# Git Bash
source .venv/Scripts/activate
```

### 3. 依存ライブラリのインストール

```bash
pip install -r requirements.txt
```

### 4. Playwrightブラウザエンジンのインストール

```bash
playwright install chromium
```

### 5. 設定ファイルの編集

#### `config/settings.yaml`

```yaml
outlook:
  account_name: "your-email@example.com"  # ← 自分のOutlookアカウント
  folder_name: "受信トレイ/受注"            # ← 監視対象フォルダ
  polling_interval_sec: 300                # ← ポーリング間隔（秒）
```

その他の設定項目は [設定ファイル詳細](#設定ファイル詳細) を参照。

#### `config/suppliers.yaml`

9つの仕入先（書店サイト）の定義。各サイトの以下を設定する:

- `url_template` — スクレイピング対象URL（`{code}` が商品コードに置換される）
- `positive_patterns` — 在庫ありとみなすテキストパターン
- `negative_patterns` — 在庫なしとみなすテキストパターン
- `hold_limit_amount` — 保留上限金額
- `priority` — 仕入先の優先順位（小さいほど高い）

#### `config/mail_patterns.yaml`

受注メールから情報を抽出する正規表現パターンの定義。

### 6. 初回起動（DB初期化）

```bash
python main.py --once
```

これにより `data/db/main.db` が自動作成され、仕入先マスタが同期される。

---

## 起動方法

```bash
# 通常起動（メインループ + 管理画面を同時起動）
python main.py

# パイプラインを1回だけ実行して終了
python main.py --once

# 管理画面のみ起動（スクレイピング等は実行しない）
python main.py --web

# Excel台帳出力のみ
python main.py --export
```

### 通常起動時の動作

1. 設定読込・DB初期化・仕入先マスタ同期
2. Flask管理画面をバックグラウンドで起動（`http://127.0.0.1:5000`）
3. メインループ開始（`polling_interval_sec` 間隔で繰り返し）

### Windows常駐化

タスクスケジューラで `main.py` をPC起動時に自動実行する:

1. タスクスケジューラを開く
2. 「基本タスクの作成」→ トリガー: 「コンピュータの起動時」
3. 操作: プログラムの開始
   - プログラム: `C:\path\to\.venv\Scripts\python.exe`
   - 引数: `main.py`
   - 開始: `C:\path\to\project`

---

## プロジェクト構成

```
project/
├── main.py                        # エントリーポイント（メインループ統合）
├── requirements.txt               # ライブラリ一覧
├── config/
│   ├── settings.yaml              # 全体設定
│   ├── suppliers.yaml             # 仕入先マスタ定義（9サイト）
│   └── mail_patterns.yaml         # メール抽出パターン（正規表現）
├── data/
│   ├── db/                        # SQLiteファイル (main.db)
│   ├── screenshots/               # スクレイピング時のスクリーンショット
│   ├── html_snapshots/            # HTML保存
│   ├── csv/                       # 自家在庫CSVなど
│   └── output/                    # Excel台帳出力先
├── src/
│   ├── common/                    # 共通基盤
│   │   ├── database.py            #   SQLite接続・テーブル定義・マイグレーション
│   │   ├── logger.py              #   ログ機構（ファイル+コンソール、日付ローテーション）
│   │   ├── config.py              #   YAML設定読込
│   │   ├── exceptions.py          #   カスタム例外クラス
│   │   └── enums.py               #   在庫状態・注文状態等のenum
│   ├── mail/
│   │   └── outlook_reader.py      # Outlook受信メール取得（win32com）
│   ├── parser/
│   │   ├── mail_parser.py         # メール本文解析・商品情報抽出
│   │   └── code_normalizer.py     # ISBN-13/ISBN-10/ASIN正規化
│   ├── stock/
│   │   └── self_stock_checker.py  # 自家在庫CSV照合
│   ├── scraper/
│   │   ├── base_scraper.py        # 共通スクレイピング基盤（Playwright）
│   │   ├── url_builder.py         # URL生成（テンプレート/CSV参照）
│   │   ├── rakuten_books.py       # 楽天ブックス
│   │   ├── yodobashi.py           # ヨドバシ.com
│   │   ├── kinokuniya_ec.py       # 紀伊國屋ウェブストア
│   │   ├── ehon.py                # e-hon
│   │   ├── maruzen_web.py         # 丸善ジュンク堂ネットストア
│   │   ├── furuhonya.py           # 古本屋サイト
│   │   ├── maruzen_store.py       # 丸善実店舗
│   │   ├── kinokuniya_store.py    # 紀伊國屋実店舗
│   │   └── sanseido_store.py      # 三省堂実店舗
│   ├── judge/
│   │   ├── stock_judge.py         # 在庫有無判定
│   │   └── supplier_selector.py   # 仕入先振り分け（優先順位 + 保留戦略）
│   ├── hold/
│   │   ├── hold_manager.py        # 保留バケット管理
│   │   └── rescrape_trigger.py    # 閾値到達時の再スクレイピング
│   ├── mailer/
│   │   └── auto_mailer.py         # 実店舗向け自動メール送信
│   ├── export/
│   │   └── excel_exporter.py      # 処理台帳・仕入台帳のExcel出力
│   └── web/
│       ├── app.py                 # Flask管理画面
│       └── templates/             # HTMLテンプレート（6画面）
├── tests/                         # テストコード
└── logs/                          # ログファイル出力先
```

---

## データベース設計

SQLite（`data/db/main.db`）に以下の11テーブルを持つ。

### テーブル関連図

```
messages 1──→多 order_items
order_items 多──→1 suppliers (planned/final)
order_items 1──→多 scrape_results
order_items 1──→多 outgoing_mails
suppliers 1──→1 url_rules
suppliers 1──→多 extraction_patterns
suppliers 1──→1 hold_buckets
hold_buckets 1──→多 hold_items
hold_items 多──→1 order_items
```

### テーブル一覧

| テーブル | 説明 | 1行の単位 |
|---|---|---|
| `messages` | Outlookから取得した受信メール | 1メール |
| `order_items` | メールから抽出した商品（処理台帳の1行） | 1商品 |
| `self_stock` | 自家在庫CSV（洗い替え） | 1商品コード |
| `suppliers` | 仕入先マスタ（9サイト） | 1仕入先 |
| `url_rules` | 各仕入先のURL生成ルール | 1仕入先 |
| `extraction_patterns` | HTMLからの抽出パターン定義 | 1パターン |
| `scrape_results` | スクレイピング結果（履歴蓄積、上書きしない） | 1回の取得 |
| `hold_buckets` | 仕入先ごとの保留バケット | 1仕入先 |
| `hold_items` | バケットにぶら下がる個別保留商品 | 1商品 |
| `outgoing_mails` | 送信メール履歴 | 1送信 |
| `logs` | システムログ | 1イベント |

### 主要カラム詳細

#### order_items

| カラム | 型 | 説明 |
|---|---|---|
| `id` | INTEGER PK | 自動採番 |
| `message_id` | INTEGER FK | 元メール |
| `order_number` | TEXT | 注文番号 |
| `product_code_raw` | TEXT | 元の商品コード |
| `product_code_normalized` | TEXT | 正規化済みコード（ISBN-13等） |
| `product_name` | TEXT | 商品名 |
| `amount` | INTEGER | 金額 |
| `quantity` | INTEGER | 数量（デフォルト1） |
| `current_status` | TEXT | PENDING / SELF_STOCK / HOLD / ORDERED / ERROR |
| `planned_supplier_id` | INTEGER FK | 振り分け先仕入先 |
| `assigned_at` | TEXT | 振分日時 |

#### scrape_results

| カラム | 型 | 説明 |
|---|---|---|
| `order_item_id` | INTEGER FK | 対象商品 |
| `supplier_id` | INTEGER FK | スクレイピング先サイト |
| `availability_status` | TEXT | AVAILABLE / UNAVAILABLE / UNKNOWN / ERROR |
| `raw_stock_text` | TEXT | マッチした在庫テキスト |
| `html_snapshot_path` | TEXT | 保存HTMLパス |
| `screenshot_path` | TEXT | スクリーンショットパス |

---

## メインパイプライン処理フロー

`main.py` が `polling_interval_sec` 秒ごとに以下を順番に実行する:

```
1. fetch_new_mails()          Outlookから新着メール取得 → messages
2. parse_pending_messages()   メール解析 → order_items
3. import_self_stock_csv()    自家在庫CSV読込 → self_stock
4. check_self_stock()         自家在庫照合 → SELF_STOCK更新
5. _run_scraping()            PENDING商品を全有効サイトでスクレイピング → scrape_results
6. assign_pending_items()     在庫ありの仕入先から振り分け → HOLD更新
7. process_hold_assignments() 保留バケットに商品を登録 → hold_items
8. process_rescrape()         閾値到達バケットを再スクレイピング
9. process_auto_mails()       確定商品の自動メール送信 → outgoing_mails
10. export_all()              処理台帳・仕入台帳をExcel出力
```

### エラーハンドリング

各ステップは独立して try/except で囲まれている。1つのステップでエラーが発生しても、ログに記録してスキップし、次のステップに進む。致命的エラー（DB接続不可等）のときのみ全体が停止する。

---

## 管理画面

`http://127.0.0.1:5000` でアクセス可能（通常起動時はバックグラウンドで自動起動）。

| 画面 | URL | 説明 |
|---|---|---|
| 処理台帳 | `/` | 全商品の一覧・ステータスフィルタ・統計サマリー |
| 仕入台帳 | `/suppliers` | 仕入先ごとの保留合計・件数・ステータス |
| 商品詳細 | `/item/<id>` | スクレイピング結果履歴・スクリーンショット表示 |
| 設定 | `/settings` | 仕入先ON/OFF・優先順位・保留上限の変更 |
| ログ | `/logs` | システムログ最新200件 |

---

## 設定ファイル詳細

### config/settings.yaml

| セクション | キー | デフォルト | 説明 |
|---|---|---|---|
| `outlook` | `account_name` | - | 監視するOutlookアカウント名 |
| | `folder_name` | `受信トレイ` | 監視フォルダ（`/`区切りで階層指定可） |
| | `polling_interval_sec` | `300` | メール確認間隔（秒） |
| `database` | `path` | `data/db/main.db` | SQLiteファイルパス |
| `scraping` | `timeout_sec` | `30` | ページ読込タイムアウト（秒） |
| | `headless` | `true` | ヘッドレスモード（false=ブラウザ表示） |
| | `max_retries` | `2` | リトライ回数 |
| `hold` | `strategy` | `fill_smallest` | 保留戦略（下記参照） |
| `mail` | `confirmation_mode` | `false` | true=実送信せずログのみ |
| | `max_send_per_run` | `10` | 1回の実行で送る最大件数 |
| `web` | `host` | `127.0.0.1` | 管理画面ホスト |
| | `port` | `5000` | 管理画面ポート |

### 保留振り分けロジック（3段階優先順位）

クライアント仕様に基づく3段階の振り分け優先順位：

| 優先順 | 条件 | 振り分け先の選び方 |
|---|---|---|
| **第1位** | 保留中金額 < 最低積み上げライン AND 在庫あり | その中で**最小保留合計金額**の仕入先 |
| **第2位** | 保留中金額 ≥ 最低積み上げライン AND 在庫あり | その中で**最小保留合計金額**の仕入先 |
| **第3位** | 在庫あり AND 保留中金額 = 0（保留受注残なし） | **仕入先間の優先順位順**（`priority`値） |

- 第2位の仕入先が自動発注対象の場合、閾値到達時点で自動発注/自動メール送信を実行
- ECサイトと店頭在庫は共通のロジックで処理される

### config/suppliers.yaml

各仕入先に対して以下を定義する:

```yaml
- code: "rakuten_books"           # 仕入先コード（一意キー）
  name: "楽天ブックス"              # 表示名
  category: "ec"                  # ec（通販）/ store（実店舗）
  scrape_enabled: true            # スクレイピングON/OFF
  auto_mail_enabled: false        # 自動メール送信ON/OFF
  priority: 1                     # 優先順位（小さいほど高い）
  hold_limit_amount: 30000        # 保留上限金額（最低積み上げライン）
  hold_limit_days: 14             # 保留上限日数
  mail_limit_amount: 30000        # メール送信閾値金額
  mail_limit_days: 14             # メール送信閾値日数
  mail_unit_price_limit: 50000    # 制限単価（高額品の除外、0=無制限）
  mail_quantity_limit: 0          # 制限個数（0=無制限）
  positive_patterns:              # 在庫ありテキスト（部分一致）
    - "在庫あり"
    - "24時間以内に出荷"
  negative_patterns:              # 在庫なしテキスト（部分一致）
    - "品切れ"
    - "販売終了"
  url_mode: "template"            # template / csv_lookup
  url_template: "https://...?q={code}"  # {code}が商品コードに置換
  mail_to_address: ""             # 自動メール宛先（店頭のみ）
```

**仕入先は全40件定義済み:**
- EC 6件: ヨドバシ / 楽天ブックス / 紀伊國屋EC / e-hon / 丸善ジュンク堂Web / 日本の古本屋
- 丸善ジュンク堂 店頭 28店舗（各店舗ごとに個別エントリ）
- 紀伊國屋 店頭 4店舗
- 三省堂 店頭 2店舗

### config/mail_patterns.yaml

メール本文から情報を抽出する正規表現パターン。`group` でキャプチャグループ番号を指定:

```yaml
patterns:
  order_number:
    - pattern: '注文番号[：:\s]*([A-Za-z0-9\-]+)'
      group: 1
  product_code:
    - pattern: '(978[\d\-]{10,})'
      group: 1
      type: "isbn13"
```

---

## 商品コード正規化ルール

`src/parser/code_normalizer.py` が以下のルールで商品コードを正規化する:

| 入力 | 処理 | 出力 |
|---|---|---|
| ISBN-13（978/979始まり13桁） | チェックディジット検証、そのまま | `9784123456789` |
| ISBN-10（10桁） | ISBN-13に変換 | `9784123456789` |
| ASIN（B始まり10桁英数字） | 大文字化してそのまま | `B0XXXXXXXXX` |
| 13桁以上の管理番号 | 先頭13桁をISBN-13として切出し | `9784123456789` |
| ハイフン付きコード | ハイフン除去後に上記ルール適用 | - |

---

## スクレイピングの仕組み

### 共通処理（base_scraper.py）

1. Playwright Chromium をヘッドレスで起動
2. URLにアクセス（タイムアウト付き）
3. `page.content()` でHTML全体を保存
4. `page.screenshot()` でスクリーンショット保存
5. DOM全テキストノードを抽出し、属性（タグ名、class、id、セレクタ）を付与
6. suppliers.yaml の `positive_patterns` / `negative_patterns` と部分一致で在庫判定
7. 結果を `scrape_results` テーブルに履歴として保存（上書きしない）

### サイト固有スクレイパー

各サイトは `BaseScraper` を継承する。現時点では共通処理のみで動作するが、サイト固有の処理（ログイン、特殊なDOM操作等）が必要な場合はメソッドをオーバーライドして拡張する。

### 新しいサイトの追加方法

1. `src/scraper/new_site.py` を作成:

```python
from src.scraper.base_scraper import BaseScraper

class NewSiteScraper(BaseScraper):
    supplier_code = "new_site"
```

2. `src/scraper/__init__.py` の `SCRAPER_REGISTRY` にエントリ追加
3. `config/suppliers.yaml` に仕入先定義を追加

---

## 保留ロジック

### 処理フロー

```
在庫ありの仕入先を抽出
    ↓
3段階優先順位で振り分け先を決定:
    第1位: 保留中金額 < 最低積み上げライン AND 在庫あり → 最小保留合計金額
    第2位: 保留中金額 ≥ 最低積み上げライン AND 在庫あり → 最小保留合計金額
    第3位: 在庫あり AND 保留中金額 = 0 → 仕入先間優先順位順
    ↓
order_items.current_status = 'HOLD'
order_items.planned_supplier_id = 選択された仕入先
    ↓
hold_buckets / hold_items に登録
    ↓
バケットの total_amount ≥ hold_limit_amount → THRESHOLD_REACHED
    ↓
再スクレイピング実行
    ↓
在庫あり → current_status = 'ORDERED'
    ├─ 自動メール対象店舗 → メール自動送信
    └─ それ以外 → 手動電話連絡待ち表示
在庫なし → 保留解除、在庫切れ金額分をマイナスして結果表示
```

### 閾値到達時の再スクレイピング

- `hold_buckets.status = 'THRESHOLD_REACHED'` のバケットが対象
- `hold_limit_days` を超えた経過日数のバケットも対象
- 再スクレイピング結果は `scrape_results` に新規行として追加（履歴保持）
- まだ在庫がある商品のみ発注候補として確定
- 在庫切れ判明分は金額をマイナスし、仕入先なしに分類して処理台帳に表示

---

## 自動メール送信

### 対象

- `suppliers.auto_mail_enabled = true` の仕入先（主に実店舗向け）
- `order_items.current_status = 'ORDERED'` の商品
- 未送信のもののみ（`outgoing_mails` に SUCCESS がないもの）

### テンプレート

```
件名: 【注文依頼】{product_name} ({product_code})
本文:
  {supplier_name} 御中
  ...
  商品名: {product_name}
  商品コード: {product_code}
  数量: {quantity}冊
  金額: {amount}円
```

### 安全弁

- `mail.confirmation_mode: true` → 実送信せずログのみ記録（テスト用）
- `mail.max_send_per_run: 10` → 1回のパイプラインで送る上限
- 送信済みの商品には再送信しない

---

## Excel台帳出力

`data/output/` に以下の2ファイルが出力される:

### 処理台帳 (`processing_ledger_YYYYMMDD_HHMMSS.xlsx`)

- 1商品1行
- 列: No. / 管理番号 / 受信日 / 商品名 / 商品コード / 金額 / 数量 / 自家在庫 / 状態 / 予定仕入先 / 振分日 / 各仕入先の在庫結果
- 在庫ステータスに応じた色分け（緑=あり、赤=なし、黄=不明）
- オートフィルタ・ウィンドウ枠固定付き

### 仕入台帳 (`supplier_ledger_YYYYMMDD_HHMMSS.xlsx`)

- 1仕入先1行
- 列: No. / 仕入先コード / 仕入先名 / カテゴリ / 保留合計金額 / 保留件数 / 最経過日数 / 保留上限金額 / ステータス / 保留商品1~5

---

## 開発ガイド

### 依存ライブラリ

| ライブラリ | 用途 |
|---|---|
| `pywin32` | Outlook連携（win32com） |
| `playwright` | ブラウザ操作・スクレイピング |
| `openpyxl` | Excel読み書き |
| `flask` | 管理画面Webサーバー |
| `beautifulsoup4` | HTML解析 |
| `lxml` | HTMLパーサー（高速） |
| `pyyaml` | YAML設定読込 |

### モジュール依存関係

```
main.py
  ├── src/mail/outlook_reader.py     → common/*
  ├── src/parser/mail_parser.py      → common/*, parser/code_normalizer.py
  ├── src/stock/self_stock_checker.py → common/*, parser/code_normalizer.py
  ├── src/scraper/*                  → common/*, scraper/base_scraper.py, scraper/url_builder.py
  ├── src/judge/supplier_selector.py → common/*, judge/stock_judge.py
  ├── src/hold/hold_manager.py       → common/*
  ├── src/hold/rescrape_trigger.py   → common/*, hold/hold_manager.py, scraper/*
  ├── src/mailer/auto_mailer.py      → common/*
  ├── src/export/excel_exporter.py   → common/*
  └── src/web/app.py                 → common/*
```

### テストの実行

```bash
# 全テスト
python -m pytest tests/

# 特定モジュールのテスト
python -m pytest tests/test_code_normalizer.py -v
```

### デバッグモード

```yaml
# config/settings.yaml
scraping:
  headless: false    # ブラウザを表示してスクレイピング動作を目視確認
logging:
  level: "DEBUG"     # 詳細ログを出力
mail:
  confirmation_mode: true  # メールを送信せずログのみ
```

---

## トラブルシューティング

| 症状 | 原因 | 対処 |
|---|---|---|
| `MailReadError: Outlook接続に失敗` | Outlookが起動していない | Outlookを起動してから再実行 |
| スクレイピング結果が全て UNKNOWN | `positive_patterns` / `negative_patterns` がサイトのテキストと不一致 | ブラウザでサイトを開き、実際の在庫表示テキストを確認して `suppliers.yaml` を更新 |
| 保留バケットが閾値到達しない | `hold_limit_amount` が大きすぎる | `config/suppliers.yaml` または管理画面の設定で上限金額を調整 |
| メールが送信されない | `auto_mail_enabled: false` または `mail_to_address` が空 | `suppliers.yaml` でメール設定を確認 |
| `confirmation_mode` が有効 | テスト用設定のまま | `settings.yaml` で `confirmation_mode: false` に変更 |
| Excel出力が空 | `order_items` にデータがない | `python main.py --once` でパイプラインを実行してからExport |

---

## 要確認事項（クライアント向け）

以下はクライアントに確認して設定を確定させる必要がある:

1. **各サイトのURLテンプレート**: 実際のサイトURLを確認して `suppliers.yaml` を修正
2. **在庫パターンテキスト**: 各サイトの実際の在庫表示テキストを確認
3. **メール送信先アドレス**: 実店舗の `mail_to_address` を設定
4. **自家在庫CSVフォーマット**: 実際のCSVの列構成を確認（現在は「商品コード, 在庫数」を想定）
5. **各店舗の保留上限金額**: 仕入先ごとの `hold_limit_amount`（最低積み上げライン）を設定
6. **メール制限単価/個数**: 高額品除外用の `mail_unit_price_limit` / `mail_quantity_limit` を設定
