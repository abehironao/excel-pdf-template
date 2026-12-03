# Excel PDF Template

[![CI](https://github.com/abehironao/excel-pdf-template/actions/workflows/ci.yml/badge.svg)](https://github.com/abehironao/excel-pdf-template/actions/workflows/ci.yml)

**Excel テンプレート** と **PDF** を、同じレイアウトで作るサンプルです。題材は見積書です。

データから Excel（.xlsx）と PDF を作れます。Excel で値を直してアップロードすると、その内容で PDF を作り直せます。
PDF は HTML テンプレートから Playwright（Chromium）で作るので、LibreOffice は使いません。

| Excel（入力するセルは黄色）                                        | PDF                                                            |
| ------------------------------------------------------------------ | -------------------------------------------------------------- |
| <img src="docs/images/excel.png" alt="Excel の見積書" width="400"> | <img src="docs/images/pdf.png" alt="PDF の見積書" width="400"> |

## 流れ

```mermaid
flowchart LR
  json["データ（JSON）"] -- generate --> xlsx["見積書.xlsx"]
  xlsx -- "Excel で値を直す" --> edited["見積書.xlsx（修正後）"]
  edited -- "convert<br>値を読む → Zod で検証 → 再計算" --> html["HTML テンプレート"]
  json -- generate --> html
  html -- Chromium --> pdf["見積書.pdf"]
```

- **generate**: データを Excel テンプレートに書き込み、同じデータから PDF も作ります
- **convert**: Excel の入力するセルだけを読み、検証して、PDF を作ります

## 特徴

- **レイアウトを変えられない Excel テンプレート**
  - 入力するセル（黄色）だけロックを外し、シートを保護しています。列の幅、行、書式は変更できません
  - 入力規則：数量・単価は整数、税率は 10 / 8、敬称は 御中 / 様 から選ぶ
  - テンプレートはコード（[build-template.ts](src/excel/build-template.ts)）から作るので、レイアウトの変更をレビューできます
- **セルは名前で読む**
  - `quote_no`、`item_unit_price` などの名前を付けたセルを読みます。セルの位置（`G3` など）はコードに書きません
- **金額はサーバーで計算し直す**
  - Excel の数式は、入力中に合計を見るためのものです。PDF の金額は、入力値から計算し直します
  - 消費税は税率ごとに合計してから 1 回だけ計算し、1 円未満は切り捨てます（インボイス制度のルール）
- **どこが悪いか分かるエラー**
  - 例: `明細 3 行目: 単価は数値で入力してください`
  - 「１２０,０００」「2026/12/1」のように文字で入力された数字や日付も読めます
  - 有効期限は日付のほか、「今月末まで」のような文字でも入力できます
- **フォントを埋め込んだ PDF**
  - Noto Sans JP を PDF に埋め込むので、どの環境でも同じ見た目になります。サーバーに日本語フォントを入れる必要はありません

## PDF を作る方法の比較

Excel から PDF を作る方法は、主に 3 つあります。

|                  | LibreOffice（headless）                              | Microsoft Graph API                                  | HTML ＋ Chromium（このリポジトリ）                       |
| ---------------- | ---------------------------------------------------- | ---------------------------------------------------- | -------------------------------------------------------- |
| しくみ           | .xlsx をそのまま PDF に変換                          | OneDrive / SharePoint に置いた .xlsx を PDF に変換   | Excel から値だけを読み、HTML テンプレートから PDF を作る |
| 費用             | 無料（オープンソース）                               | Microsoft 365 のライセンスが必要                     | 無料（オープンソース）                                   |
| Excel との見た目 | フォント、改ページ、行の高さが **ずれることがある**  | **Excel にいちばん近い**                             | 別のテンプレートなので、**同じ形に作る必要がある**       |
| サーバーの準備   | LibreOffice と日本語フォントのインストール（大きい） | Entra ID のアプリ登録と認証情報。外部 API との通信   | Chromium（`playwright install` で入る）                  |
| 速さ・同時実行   | 1 プロセスで順番に変換するのが基本                   | アップロードと変換の通信が必要。API の回数制限がある | ブラウザを使い回せる。1 枚 約 0.1 秒                     |
| テスト・修正     | 見た目の確認は Excel / LibreOffice を開く必要がある  | テストに M365 の環境が必要                           | HTML / CSS なのでブラウザで確認でき、テストしやすい      |
| 向いている使い方 | Excel を自由に編集し、その見た目のまま PDF にしたい  | 見た目の再現が最優先で、M365 を使っている            | 書式は固定で、**値だけ** を編集する                      |

このリポジトリは「書式は固定で、値だけを編集する」運用を想定しているので、HTML ＋ Chromium を選びました。

## 使い方

Node.js 22 と pnpm が必要です。

```bash
pnpm install
pnpm exec playwright install chromium

# データから .xlsx と .pdf を作る → out/Q-2026-0001.xlsx, out/Q-2026-0001.pdf
pnpm quote generate examples/quote.json

# Excel で値を直したあと、.xlsx から .pdf を作る
pnpm quote convert out/Q-2026-0001.xlsx --out out/converted
```

入力に問題があるときは、エラーを表示して終了します（終了コード 1）。

```
$ pnpm quote convert templates/quote.xlsx
エラーがあります:
  - 見積番号を入力してください
  - 発行日を入力してください
  ...
```

### Web API

`pnpm start` でサーバーが起動します（http://localhost:3000 、ポートは `PORT` で変更できます）。
ブラウザで開くと、.xlsx をアップロードして PDF を受け取る画面が出ます。

<img src="docs/images/upload.png" alt="アップロード画面（エラーの表示例）" width="500">

| メソッド | パス               | 入力                          | 出力                     |
| -------- | ------------------ | ----------------------------- | ------------------------ |
| POST     | `/api/quotes/xlsx` | JSON（見積データ）            | .xlsx（generate と同じ） |
| POST     | `/api/quotes/pdf`  | JSON（見積データ）            | .pdf（generate と同じ）  |
| POST     | `/api/conversions` | multipart/form-data の `file` | .pdf（convert と同じ）   |
| GET      | `/api/template`    | なし                          | 空のテンプレート .xlsx   |
| GET      | `/health`          | なし                          | `{ "status": "ok" }`     |

```bash
# データから .xlsx を作る
curl -OJ -X POST -H 'Content-Type: application/json' \
  --data @examples/quote.json http://localhost:3000/api/quotes/xlsx

# .xlsx から .pdf を作る
curl -OJ -F file=@Q-2026-0001.xlsx http://localhost:3000/api/conversions
```

- ファイル名は見積番号になります（例: `Q-2026-0001.pdf`）
- 入力に問題があるときは 400 で、CLI と同じエラーを返します: `{ "errors": ["明細 3 行目: 単価は数値で入力してください"] }`
- 送信できるデータは 1 MB までです（超えると 413）
- Chromium はサーバーの起動時に 1 回だけ立ち上げ、すべてのリクエストで使い回します

### コマンド

| コマンド              | 内容                                                             |
| --------------------- | ---------------------------------------------------------------- |
| `pnpm quote`          | CLI（`generate` / `convert`）                                    |
| `pnpm start`          | Web API とアップロード画面のサーバー                             |
| `pnpm build:template` | テンプレート（`templates/quote.xlsx`）をコードから作り直す       |
| `pnpm sample`         | サンプルの HTML / PDF / .xlsx を `out/` に作る（見た目の調整用） |
| `pnpm test`           | テスト（Vitest）。PDF のページ数、文字、フォントの埋め込みも確認 |
| `pnpm lint`           | ESLint                                                           |
| `pnpm typecheck`      | 型チェック                                                       |

## ディレクトリ構成

```
src/
├── quote/    見積書のデータ：Zod スキーマ、税の計算、サンプルデータ
├── excel/    Excel：テンプレートの作成、値の書き込み、値の読み取り
├── html/     PDF 用の HTML テンプレート（Hono JSX）
├── pdf/      Playwright で HTML → PDF、フォントの読み込み
├── cli/      generate / convert コマンド
├── api/      Web API（Hono）とアップロード画面
├── scripts/  テンプレートとサンプルを作るスクリプト
└── quote-files.ts  .xlsx / .pdf を作る処理（CLI と API で共通）
templates/quote.xlsx   Excel テンプレート
examples/quote.json    generate の入力例
```

## 技術スタック

TypeScript / Zod 4 / ExcelJS / Hono（API、JSX）/ Playwright（Chromium）/ Vitest / ESLint / Prettier

## ライセンス

[MIT](LICENSE)

PDF に埋め込む Noto Sans JP は [SIL Open Font License 1.1](https://openfontlicense.org/) です。
データの会社名、住所、登録番号はすべて架空のものです。
