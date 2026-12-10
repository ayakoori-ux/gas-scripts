# gas-scripts

Google Apps Script（GAS）のスクリプト集です。スクリプトごとにフォルダを分け、[clasp](https://github.com/google/clasp) で GAS に反映します。

## スクリプト一覧

| フォルダ | 内容 |
|---|---|
| [sales-summary-dashboard](sales-summary-dashboard/) | 売上データを月ごとに集計してサマリーと棒グラフを作成（毎朝9時に自動実行） |
| [email-classifier](email-classifier/) | 「要処理」ラベルのメールを Claude で分類・要約し、シート記録と Slack 通知（5分おきに自動実行） |

## 準備（最初の1回だけ）

1. Node.js をインストールする
2. https://script.google.com/home/usersettings で「Google Apps Script API」をオンにする
3. `npx @google/clasp login` で Google アカウントにログインする

## 使い方

各スクリプトのフォルダで次のコマンドを実行します。

- `npx @google/clasp push` … ローカルの変更を GAS に反映
- `npx @google/clasp pull` … GAS エディタの変更をローカルに取り込む
- `npx @google/clasp open-script` … GAS エディタを開く

秘密情報（API キーなど）はコードに書かず、GAS の「スクリプト プロパティ」に保存します。
