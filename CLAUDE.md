# CLAUDE.md

このファイルは、このリポジトリで作業する Claude Code 向けのガイドです。

## プロジェクト概要

Google Apps Script（GAS）のスクリプトをまとめて管理するリポジトリです。

- 1つのスクリプト（GAS プロジェクト）＝ 1つのフォルダ
- ローカルで編集し、[clasp](https://github.com/google/clasp)（Google 公式の CLI）で GAS に反映する
- ランタイムは V8（`appsscript.json` の `"runtimeVersion": "V8"`）

## ディレクトリ構成

```
gas-scripts/
├── CLAUDE.md
├── README.md
├── .gitignore
└── <スクリプト名>/        # 例: gmail-to-sheet/
    ├── .clasp.json       # 紐づく GAS プロジェクトの scriptId（rootDir は "."）
    ├── appsscript.json   # マニフェスト（タイムゾーン・権限スコープなど）
    ├── README.md         # 何をするスクリプトか・使い方・トリガー設定
    └── *.js              # ソースコード
```

- フォルダ名は英小文字とハイフン（例: `gmail-to-sheet`）。
- 新しいスクリプトを追加したら、ルートの `README.md` のスクリプト一覧に1行追加する。

## clasp の使い方

clasp はプロジェクトごとにインストールせず `npx` で実行する。コマンドは各スクリプトのフォルダで実行する。

- `npx @google/clasp login` … Google アカウントでログイン（最初の1回だけ）
- `npx @google/clasp create --type standalone --title "<名前>" --rootDir .` … 新しい GAS プロジェクトを作成
  - スプレッドシートなどに紐づける場合は `--type sheets` など、または既存のものを `clone <scriptId>`
- `npx @google/clasp push` … ローカルの変更を GAS に反映
- `npx @google/clasp pull` … GAS エディタで直した内容をローカルに取り込む
- `npx @google/clasp open-script` … ブラウザで GAS エディタを開く

注意:
- `clasp push` は GAS 側のファイルを**上書き**する。GAS エディタで直接編集した可能性があるときは、先に `pull` して差分を確認する。
- `clasp login` や `clasp create` などブラウザでの認証が必要な操作は、ユーザーに実行してもらう。
- 初めての利用時は https://script.google.com/home/usersettings で「Google Apps Script API」をオンにする必要がある。

## GAS のコーディング規約

- UI の文言・コメント・ログは日本語で書く。
- `import` / `export`（ES Modules）は使えない。同じプロジェクトの全ファイルはグローバルスコープを共有するため、関数名・定数名が他のファイルと重ならないようにする。
- `const` / `let`、アロー関数、テンプレート文字列などの V8 の構文は使ってよい。
- 公開しない補助関数は名前の末尾に `_` を付ける（例: `formatDate_`）。GAS エディタの実行メニューやトリガーの選択肢に出なくなる。
- 実行時間の上限（1回6分）とクォータを意識する。スプレッドシートは `getValues()` / `setValues()` でまとめて読み書きし、セルを1つずつ読み書きするループは避ける。
- 処理の要所で `console.log()` を使い、エラーは `try/catch` で捕まえて内容がわかるログを残す。
- 必要な権限スコープは `appsscript.json` の `oauthScopes` で最小限に絞る。

## セキュリティ

- API キー・パスワード・Webhook URL などの秘密情報はコードに書かない。**スクリプト プロパティ**（GAS エディタの「プロジェクトの設定」→「スクリプト プロパティ」）に保存し、`PropertiesService.getScriptProperties().getProperty('キー名')` で読む。
- 必要なプロパティ名は、各スクリプトの README に一覧で書いておく（値は書かない）。
- `~/.clasprc.json`（clasp のログイン情報）は絶対にリポジトリに入れない。
- スプレッドシートやフォルダの ID は秘密情報ではないが、個人のファイルを指す場合はスクリプト プロパティに置くことを優先する。

## 動作確認

- GAS はローカルでは実行できないため、`clasp push` したあと GAS エディタで関数を実行し、「実行ログ」で確認する。
- いきなり本番データを変更しない。テスト用のスプレッドシート・ラベルなどで試してから本番に切り替える。
- メール送信・ファイル削除など取り消せない処理は、実行前にユーザーに確認する。

## Git 運用ルール

**コードを変更したら、そのたびにコミットして GitHub にプッシュすること。**

1. 作業前に `git status` と `git pull` で最新の状態を確認する。
2. 1つの変更（スクリプト追加・修正など）が終わるごとにコミットする。変更をまとめて溜め込まない。
3. コミット後は必ず `git push` で GitHub のリモート（`origin`）に反映する。
4. コミットメッセージは日本語で、何を・なぜ変更したかを簡潔に書く。
   - 例: `gmail-to-sheet: 添付ファイル名も記録するように変更`
5. `git add .` ではなく、変更したファイルを指定してステージする。
6. `push --force`、`reset --hard` などの履歴を書き換える操作はユーザーの確認なしに行わない。
7. プッシュが失敗した場合（認証エラー・競合など）は、勝手に回避せずユーザーに報告する。
8. `.clasprc.json`・`.env`・秘密情報を含むファイルは絶対にステージしない。
