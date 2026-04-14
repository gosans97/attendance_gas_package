# 個人用出勤台帳 v2（Google Spreadsheet + Apps Script）

このパッケージは、**Google Spreadsheet をデータ保存先にし、Apps Script の Web アプリでスマホから打刻する**ための改修版一式です。

改修版の設計基準は [docs/00_要件定義書.md](./docs/00_要件定義書.md) にまとめています。

## できること

- スマホから **出勤** / **退勤** をワンタップ登録
- 交通手段を **車 / 自転車 / 徒歩 / 自宅** から選択
- 1日に **複数セッション** 記録可能
- 後から **開始時刻 / 終了時刻 / 交通手段 / メモ** を編集可能
- Google Spreadsheet 上で PC から記録確認可能
- Dashboard シートで **日次・月次の合計確認** が可能
- 初期設定時に **新規 Spreadsheet を自動作成** 可能
- エラーを **初期設定不足 / データ異常 / 入力エラー** に分けて表示
- 日付切替時の **不要な Spreadsheet I/O を削減**

## 同梱物

- `apps-script/`
  - `Main.gs` : 公開関数と打刻処理
  - `Storage.gs` : Spreadsheet の初期化・snapshot 読込・更新
  - `Utils.gs` : 日付処理・バリデーション・エラー整形
  - `Index.html` : スマホ向け UI
  - `appsscript.json` : manifest
- `docs/`
  - `00_要件定義書.md`
  - `01_導入手順.md`
  - `02_運用手順.md`
  - `03_レビュー報告.md`
  - `04_保守と更新.md`
  - `05_トラブルシュート.md`
  - `06_本番導入チェックリスト.md`
- `templates/`
  - `attendance_preview.xlsx` : 期待レイアウトの参考テンプレート
  - `sample_sessions.csv` : サンプル生データ
- `tests/`
  - `manual_test_cases.md` : 手動確認シナリオ

## 最短導入ルート

### A. いちばん簡単（おすすめ）
1. Google Spreadsheet を 1 つ作る
2. `拡張機能 > Apps Script` を開く
3. `apps-script/` 配下のファイルをコピペ
4. `initializeContainerBoundSpreadsheet()` を 1 回実行
5. `Deploy > New deployment > Web app`
6. URL をスマホのホーム画面に追加

### B. ローカル管理したい場合
1. `script.new` で standalone Apps Script を作る
2. `clasp` で `apps-script/` を push
3. Web app として deploy
4. 初回アクセス時に UI から Spreadsheet を新規作成して初期化

## 重要な前提

- 個人利用前提です
- タイムゾーンは **Asia/Tokyo** 想定です
- データ構造を守るため、**Sessions シートの列順は変えない**でください
- 読み取り系 API はシートを自動修復しません。構造破損時は初期化または復旧が必要です
- このパッケージは Apps Script 実行環境そのものでは未デプロイです。  
  同梱の `03_レビュー報告.md` に、今回こちらで確認できた範囲と未確認範囲を整理しています
