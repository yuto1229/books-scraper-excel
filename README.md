# Books to Scrape データ収集・Excel自動整形ツール

スクレイピング練習用サイト [Books to Scrape](https://books.toscrape.com/) から書籍情報を自動取得し、`pandas` で整形したうえで見やすいExcelファイル（`.xlsx`）として出力するPythonツールです。

クラウドワークス等の案件で求められる「**データ取得 → 整形 → 納品用Excel作成 → エラー対策・ログ出力**」の一連のフローを想定して実装しています。

---

## 主な機能・特徴

- **複数ページの自動巡回**
  - ページネーション（`Next` リンク）を辿り、指定したページ数（デフォルト3ページ・60件）を自動取得します。
  - サーバー負荷を抑えるため、ページ遷移ごとに待機時間（`time.sleep`）を入れています。
- **データ整形（pandas）**
  - 価格文字列（例: `£51.77`）から通貨記号を除去し、数値型（`float`）へ変換します。
  - 5段階評価（`One`〜`Five`）を数値（`1`〜`5`）に変換します。
- **納品レベルの見やすいExcel出力（openpyxl）**
  - ヘッダー行の装飾（太字・ネイビー背景・白文字・行高調整）
  - 全セルへの罫線、列ごとの配置・数値書式（`#,##0.00`）の調整
  - データ量に応じた列幅の自動調整（最大幅60の上限付き）
  - オートフィルタ設定・先頭行（ヘッダー）の固定
- **実務を想定したエラー対策・ログ管理**
  - `requests.Session()` による接続再利用、`User-Agent` ヘッダー・タイムアウト設定
  - HTTPステータス確認、`Timeout` / `HTTPError` / `RequestException` の個別捕捉
  - 1件ごとのHTML解析エラーは警告ログを残してスキップし、処理全体の停止を防止
  - コンソールと `scraper.log` の両方へのログ出力
  - 出力先Excelファイルが開かれっぱなしの場合の `PermissionError` 対策

---

## 使用技術・ライブラリ

- Python 3.12（Python 3.10以降で動作確認）
- `requests`（HTTP通信）
- `beautifulsoup4`（HTML解析）
- `pandas`（データ整形・Excel出力）
- `openpyxl`（Excelの書式・スタイル装飾）

---

## ファイル構成

```text
.
├── work3.py          # メインスクリプト
├── requirements.txt  # 依存ライブラリ一覧（任意で追加）
├── README.md         # 本ドキュメント
├── book.xlsx         # 実行後に生成されるExcelファイル
└── scraper.log       # 実行後に生成されるログファイル
```

---

## 環境構築・実行手順

### 1. リポジトリのクローン
```bash
git clone [https://github.com/](https://github.com/)<your-username>/<repo-name>.git
cd <repo-name>
```

### 2. 依存ライブラリのインストール
```bash
pip install requests beautifulsoup4 pandas openpyxl
```

（`requirements.txt` を用意している場合は `pip install -r requirements.txt` でインストールできます。）

### 3. スクリプトの実行
```bash
python work3.py
```

実行が完了すると、同じディレクトリに以下のファイルが生成されます。

- `book.xlsx`：整形済みの書籍一覧（シート名：`Books`）
- `scraper.log`：実行日時・ステータスコード・エラー内容の記録

### 出力データの列構成

| 列名 | 内容 | 形式 |
| --- | --- | --- |
| `title` | 書籍タイトル | 文字列（左揃え） |
| `price_gbp` | 価格（ポンド） | 数値（小数第2位・右揃え） |
| `rating_num` | 評価（1〜5） | 整数（中央揃え） |
| `stock` | 在庫状況 | 文字列（中央揃え） |

---

## 設定のカスタマイズ

`work3.py` 上部の定数を変更することで、取得範囲や出力先を調整できます。

```python
BASE_URL = '[https://books.toscrape.com/](https://books.toscrape.com/)'
MAX_PAGES = 3          # 取得する最大ページ数
REQUEST_TIMEOUT = 10   # タイムアウト秒数
SLEEP_SECONDS = 1      # ページ遷移間の待機秒数
OUTPUT_EXCEL = 'book.xlsx'
LOG_FILE = 'scraper.log'
```

---

## 免責事項・利用規約への配慮

- 本ツールは、スクレイピング学習・動作確認用に公開されているサンドボックスサイト **Books to Scrape** を対象としています。
- 実務や他のWebサイトで本コードを流用する際は、必ず対象サイトの **利用規約** および **`robots.txt`** を確認し、適切なリクエスト間隔（`SLEEP_SECONDS`）を設定してサーバーへ過度な負荷をかけないようご注意ください。
- 本ツールの利用によって生じたいかなる損害についても、作者は責任を負いかねます。
