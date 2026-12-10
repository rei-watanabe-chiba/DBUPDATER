# CLAUDE.md

## プロジェクト概要
Excel(.xlsx)の表記ゆれを検索・一括置換して整理する、ブラウザ単体のツール「データベース更新ツール」。ネット接続不要で、ファイルは端末から出ない。

## 構成
- `excel-seiri-tool.html` — アプリ本体(HTML/CSS/JS 1ファイル、外部依存なし。xlsx の読み書きも自前実装)。
- `testdata/` — 動作確認用の架空ダミーデータ(`ダミーデータ.xlsx`)と生成スクリプト。実データは `closedata/`(`.gitignore` 済み。コミットしない)。
- `mock/` — デザインモック。`make_mock.js` が実アプリを testdata で操作して `mock/shots/*.png` と `mock/index.html` を生成する。
- `tools/make_usertest.js` — ユーザーテスト用HTML(`usertest/index.html`、生成物)を作る。実アプリにダミーデータを埋め込み、起動時に自動で読み込む。artifact の枠で使えない `alert`/`confirm`/ダウンロードだけ生成物の末尾で差し替える(本体は変更しない)。
- `tests/run.js` — 自動テスト(Playwright)。`npm test` または `node tests/run.js`。
- `FEATURES.md` — 機能一覧とテストIDの対応表。
- `CHANGELOG.md` — 改修ログ。

## アプリ内部の要点(excel-seiri-tool.html)
- 状態は `S`。シートごとに `sh.grid`(セル値)と `sh.changed`(セル → **元の値**。変更前はここから取る)を持つ。
- セルの書き換えは必ず `commit(label, items)` を通す(履歴 `S.history` に積まれ、取り消し・やり直しの対象になる)。`items` は `{r, c, nw}`、他シートなら `sh` も指定。直接 `grid` を書き換えない。
- 変更の「削除」も履歴を途中から抜かず、元の値へ戻す新しい `commit` として積む。
- メインテーブルは canvas 描画(`draw`/`layout`/`hit`)。変更一覧(`renderChanges`/`paintChg`)は HTML の仮想スクロール。いずれも表示件数に上限を設けない。
- 上部ボタンバーは `renderBars` で生成し、クリックは `document` の `.bar button[data-act]` ハンドラに集約。
- 画面サイズ(UI)とテーブルの倍率は別。寸法は CSS 変数 `--uh/--uv/--uf` を掛ける。

## 作業ルール
1. **改修したら改修ログ(CHANGELOG.md)に追記する。** 新しいものを上に。何を・なぜ・どう変えたかを短く、関係するモックの step id も書く。
2. **画面や操作が変わる改修では、モックも更新する。** `mock/make_mock.js` の `SCREENS`/`STEPS` を、改修した箇所だけ追加・修正し、`node mock/make_mock.js` を再実行して `mock/` を一緒にコミットする。ファイル全体を作り直さない。
   - 構成は「冒頭」+「画面1 フィルター / 画面2 一括変更 / 画面3 出力」。各画面には進行上必須の代表的な操作だけを置く(網羅しない)。
   - 改修に関係する step には `tag`(改修ログの見出し名)を付ける。
   - `mock/index.html` と `mock/shots/` は生成物なので手で編集しない。
   - モックは artifact にも公開している(slug `c5e8a47d-9fd3-4ef9-a8ce-2b6b52d00af8`)。モックを更新したら `publish_files` で `mock/index.html` と `mock/shots/*.png` を同じ slug へ再公開する(`get_artifact` で base_version を取得)。
   - ユーザーテスト版も artifact に公開している(slug `901a7a25-cf48-4b89-94aa-d38b1a563487`、`downloads` 宣言済み)。アプリを改修したら `node tools/make_usertest.js` で再生成し、`publish_files` で `usertest/index.html` を `index.html` として同じ slug へ再公開する(`shared_live` は `get_artifact` の read 値)。クラウド開発でもユーザーが Claude 上で動作確認できるようにするため。
3. **改修したら自動テストを実行する(`node tests/run.js`)。** 出力は要約1行+失敗のみ(`TEST OK/NG pass N / fail N`)。失敗が出たら原因がアプリかテストかを切り分け、アプリの不具合なら直す。仕様変更でテストが古くなった場合だけテストを直す(テストを緩めて通さない)。
   - 機能を追加・変更したら、対応するテストを `tests/run.js` に追加・修正し、`FEATURES.md` の表も更新する。
   - 詳細が必要なときだけ `tests/.result.json`(全件の結果・所要時間)や `--only <ID>` `--verbose` を使う。トークン節約のため、全件の出力を貼らない。
   - 複数シート・数式のテストは `openpyxl` で一時ファイルを生成する(Python3 + openpyxl が無いと該当テストは skip)。
   - CI(GitHub Actions: `.github/workflows/test.yml`)でも push ごとに同じテストが動く。
4. 動作確認は Playwright(`require('playwright')`、Chromium 導入済み)で行う。`setInputFiles` は日本語ファイル名だと読めない環境があるため、ASCII名のコピーを渡す(`make_mock.js` 参照)。
5. 実データ・個人情報はコミットしない。testdata は架空データのみ。
6. `main` を常に最新の正とする。作業ブランチは使い捨てで、PR はユーザーが求めたときだけ作る。
   - 作業前: `git fetch --prune` して `origin/main` を取り込む。main に未マージのブランチがあれば先にユーザーへ報告する(`.claude/hooks/session-start.js` がセッション開始時に表示する)。
   - 作業後: commit・push し、テストが通ったら `main` にマージして push し、作業ブランチ(ローカル・リモート)を削除する。
   - ローカルとクラウドで同時に改修しない(特に `mock/` の画像は競合すると手で直せない)。
