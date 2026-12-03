# Roomit スコア

Roomit の「客室清掃 打刻データ」を開くたびに読み、スタッフごとの
1時間あたり部屋数（アウト換算）を出す Google Apps Script のウェブアプリ。

- 基準：アウト清掃50分・ステイ清掃30分・ベッド16分（アウトのみ）・チェック7分（アウトのみ）
- 勤務時間：その日の最初〜最後の打刻（6時間超は休憩60分を引く）
- 期間：直近30日 / 今月 / 全期間

## 設置（clasp）

```
npm i -g @google/clasp
clasp login
cd score-app
cp Config.example.gs Config.gs   # SHEET_ID と EXCLUDE を入れる
clasp create --type standalone --title "Roomit スコア" --rootDir .
clasp push -f
clasp deploy -d "Roomit スコア"
```

デプロイ後、Apps Script エディタで一度 `testScores` を実行して権限を許可する。
ウェブアプリの URL は「デプロイを管理」で確認できる。
