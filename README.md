# ちょちょうせい

参加者ページは GitHub Pages の `index.html` です。アプリ本体は Google Apps Script で動き、正本は [gas/chochousei_onefile.gs](gas/chochousei_onefile.gs) です。参加者ページは `window.CHO_API` の URL に `{fn, args}` を POST し、Apps Script の `doPost` が `API_FUNCS_` に登録された関数を呼んで JSON を返します。

## Apps Script の更新手順

1. このリポジトリの `gas/chochousei_onefile.gs` を修正します。`doPost`、`API_FUNCS_`、`PARTICIPANT_URL` は削除しないでください。
2. リポジトリのルートで `node tools/check_contract.js` を実行し、成功を確認します。GitHub Actions でも push とプルリクエストのたびに同じチェックが走ります。
3. チェックを通過した `gas/chochousei_onefile.gs` の全文を Apps Script エディタの「コード.gs」に貼り付けて保存します。
4. 「デプロイ」→「デプロイを管理」を開き、デプロイ ID が `AKfycby_XEyl` で始まる既存のデプロイの鉛筆アイコンを押します。「新バージョン」を選んで「デプロイ」を押します。「新しいデプロイ」は URL が変わるため使わないでください。
5. `https://chochousei.github.io/chochousei/?e=既存の調整ID` の `既存の調整ID` を実際の ID に置き換えて開き、調整画面が表示され、「通信に失敗しました」が出ないことを確認します。
