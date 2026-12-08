# EGC 電力取引ダッシュボード 自動更新ツール

経済産業省 電力・ガス取引監視等委員会（EGC）が毎月公表する「電力取引報」の Excel ファイルを自動取得し、ダッシュボード（`electricity_dashboard.html`）・集計データ（`data.json`）・CSV（`electricity_data.csv`）を自動更新・公開します。

## 主な分析タブ・データ整理仕様

- **概要**: 全国平均単価・新電力シェア・価格差（前年同月比 YoY 表示付き）、月次 / 12ヶ月移動平均（季節調整）切替
- **単価推移 / 販売量・内訳 / 市場シェア**: みなし vs 新電力の電圧別（特高・高圧・電灯・電力）推移
- **契約口数・家計**: `契約口数` シートから契約口数シェア（vs 販売量シェア比較）、低圧電灯の 1契約あたり月間使用量（kWh/口）・月額売上（円/口）を算出
- **地域別**: 10エリアの合計単価・電圧別単価（全電圧計 / 特高 / 高圧 / 電灯 / 電力 切替）・地域別新電力シェア推移
- **規制料金**: 自由料金比率の経年・エリア推移に加え、**経過措置（規制）電灯単価 vs みなし自由電灯単価 vs 新電力電灯単価**を比較
- **契約変更**: 域内みなし vs その他小売（新電力＋域外みなし）の新規・解約・スイッチング、一般送配電事業者（最終保障供給等）、みなし社内変更（規制⇔自由）
- **域外みなし**: 2026年1月度（令和8年1月）から公表開始された域外みなし小売のエリア別シェア・電圧別販売量・単価推移
- **CSV ダウンロード**: 画面右上の `⬇ CSVダウンロード` ボタンから、Excel 対応（UTF-8 BOM 付き・`YYYY-MM` 年月列・`%` 単位統一）の全時系列 CSV を即時取得可能

### データ整合性の前提
- **販売電力量・単価の基準統一**: 全期間（2016年4月〜）で「その他需要」を除外した4区分（特高・高圧・電灯・電力）合計に揃え、2020年4月前後のフォーマット改定による単価分母の段差を解消しています。
- **差し替え訂正への自動追従**: 各月の採用済みファイル名を `data.json` の `meta.source_files` で管理しており、`_r` 修正版だけでなく別日付ファイル名による差し替え訂正（例：`20251119001b.xlsx`）も自動で上書き反映します。
- **書式変更の自動検知**: 各シートの主要行・列ラベルを検証しているため、将来 EGC が書式変更した場合はエラー検知して通知されます。

## GitHub Actions による自動更新 & GitHub Pages 自動デプロイ

`.github/workflows/update-dashboard.yml` により、以下が自動実行されます：

- **定期実行**: 毎週月曜 09:00 JST（UTC `0 0 * * 1`）
- **手動実行**: GitHub の **Actions** タブ → `Update EGC Electricity Dashboard` → **Run workflow**
- **処理内容**:
  1. `python update_dashboard.py --auto --fail-on-error` を実行（外部ライブラリ不要）
  2. 新着・差し替え訂正の Excel があれば `data_storage/` へ保存し、`data.json` / `electricity_dashboard.html` / `electricity_data.csv` を更新
  3. 実行結果を `logs/update_history.log` および `logs/last_run.log` に保存して自動コミット＆プッシュ
  4. 続けて `deploy_pages` ジョブが最新の静的ファイルのみを GitHub Pages へ自動デプロイ

### GitHub Pages の設定（自動デプロイを有効にする）

GitHub リポジトリの **Settings → Pages → Build and deployment → Source** を **`GitHub Actions`** に切り替えてください（初回のみ）。これにより、毎週の自動更新と同時に公開ダッシュボードも確実に最新化されます。

## 検索エンジン除外（noindex）対策

- `electricity_dashboard.html`（および `update_dashboard.py` のテンプレート）と `index.html` に `<meta name="robots" content="noindex, nofollow, noarchive, noimageindex">` / `googlebot` を設定
- `.nojekyll` で Jekyll による README 自動ページ化を防止

## ローカル実行コマンド（Python 3.10+ 標準ライブラリのみで動作）

```powershell
# 自動ダウンロード＋更新（logs/ にログ保存）
python update_dashboard.py --auto

# data_storage の全Excelから data.json / HTML / CSV を完全再構築
python update_dashboard.py --rebuild

# CSV のみ再出力
python update_dashboard.py --export-csv

# 直近Excelのシート構造診断
python update_dashboard.py --inspect
```

## 補足ファイル

- `monitoring_scraper.py`: EGC「自主的取組・競争状態モニタリング報告」（四半期 PDF）から地域別シェアを抽出する別用途スクリプト（本自動更新パイプラインからは独立）。
