# EGC 電力取引ダッシュボード 自動更新ツール

経済産業省 電力・ガス取引監視等委員会（EGC）が毎月公表する「電力取引報」の Excel ファイルを自動取得し、ダッシュボード（`electricity_dashboard.html`）・集計データ（`data.json`）・CSV（`electricity_data.csv`）を更新します。

## GitHub Actions による自動実行

`.github/workflows/update-dashboard.yml` により、以下が自動実行されます：

- **定期実行**: 毎週月曜 09:00 JST（UTC `0 0 * * 1`）
- **手動実行**: GitHub の **Actions** タブ → `Update EGC Electricity Dashboard` → **Run workflow**
- **処理内容**:
  1. `python update_dashboard.py --auto --fail-on-error` を実行
  2. 新着または未適用の修正版（`_r`）Excel があれば `data_storage/` へ保存し、`data.json` / `electricity_dashboard.html` / `electricity_data.csv` を更新
  3. 実行結果を `logs/update_history.log`（1実行1行の履歴）および `logs/last_run.log`（直近の全文ログ）に保存
  4. 変更されたデータとログを自動コミット＆プッシュ
  5. EGC サイトへの到達失敗（AWS WAF ブロック等）やパースエラー時はワークフローを失敗終了させ、GitHub から通知

## 初回セットアップ手順（GitHub へ反映）

1. GitHub で新しいリポジトリを作成します（GitHub Pages を無料で使う場合は **Public**、GitHub Pages 不要で Actions のみなら **Private** でも無料枠 月2,000分内で利用できます）。
2. このフォルダで以下を実行して初回プッシュします：

```powershell
git init -b main
git add .
git commit -m "chore: initial commit with GitHub Actions auto-update"
git remote add origin https://github.com/<あなたのユーザー名>/<リポジトリ名>.git
git push -u origin main
```

3. GitHub リポジトリ画面で以下を確認・テストします：
   - **Settings → Actions → General → Workflow permissions**: ワークフロー内で `contents: write` を指定済みのため通常そのまま動作しますが、制限がある場合は「Read and write permissions」を確認してください。
   - **Actions → Update EGC Electricity Dashboard → Run workflow**: 初回の動作確認を実行してください。
   - **（GitHub Pages で閲覧する場合）Settings → Pages**: Source を **Deploy from a branch**、Branch を `main` / `/ (root)` に設定します。

## 検索エンジン除外（noindex）対策

Public リポジトリ + GitHub Pages で運用する前提で、以下の検索避け対策を入れています：

- `electricity_dashboard.html`（および `update_dashboard.py` の HTML 生成テンプレート）の `<head>` に `<meta name="robots" content="noindex, nofollow, noarchive, noimageindex">` / `googlebot` を設定
- `index.html`（ルートアクセス時のリダイレクトページ）にも同様に `noindex` を設定し、`.nojekyll` で Jekyll による README 自動ページ化を防止
- `robots.txt` で全クローラーに対して `Disallow: /` を指定

※ GitHub Pages 上のページは検索エンジンから除外されますが、Public リポジトリ本体自体は URL を知っていれば閲覧可能（GitHub 内検索の対象にもなり得る）な点だけご留意ください。

## 運用上の注意点（AWS WAF について）

EGC サイト（`www.egc.meti.go.jp`）は AWS WAF を導入しているため、GitHub Actions のクラウド環境（海外 IP）からのアクセスがブロックされる場合があります。

- **ブロックされた場合**: `logs/update_history.log` に `status=SITE_UNREACHABLE` または `dl_err>0` が記録され、ワークフローが失敗通知を出します。
- **回避策（ブロックが頻発する場合）**:
  - 手動でダウンロードした `.xlsx` を `data_storage/` に入れて push し、ワークフローを手動実行すればデータ反映〜HTML/CSV再生成だけ自動で行えます。
  - あるいはローカル PC 上で `python update_dashboard.py --auto` を Windows タスクスケジューラで定期実行し、必要なら GitHub へ push する構成に切り替えられます。

## ローカル実行コマンド

```powershell
# 自動ダウンロード＋更新（logs/ にログ保存）
python update_dashboard.py --auto

# エラー・サイト未到達時に終了コード 1 を返す（自動化向け）
python update_dashboard.py --auto --fail-on-error

# ログ保存なしで実行
python update_dashboard.py --auto --no-log
```
