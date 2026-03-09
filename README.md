# 広告バナー AI分析ツール

デイリーレポート(.xlsx) × バナー画像 → AI分析 → HTMLで保存

## Vercelへのデプロイ手順

### 1. GitHubにリポジトリを作成
1. [github.com](https://github.com) にログイン
2. 右上の「+」→「New repository」
3. リポジトリ名を入力（例: `ad-banner-analyzer`）→「Create repository」

### 2. このフォルダをGitHubにアップロード
```bash
git init
git add .
git commit -m "initial commit"
git branch -M main
git remote add origin https://github.com/あなたのユーザー名/ad-banner-analyzer.git
git push -u origin main
```

### 3. Vercelでデプロイ
1. [vercel.com](https://vercel.com) にGitHubアカウントでログイン
2. 「Add New Project」→ 作成したリポジトリを選択
3. 設定はそのまま「Deploy」をクリック
4. 数分でURLが発行されます（例: `https://ad-banner-analyzer.vercel.app`）

## 使い方

1. 発行されたURLをブラウザで開く
2. 画面上部の入力欄に **Anthropic APIキー** を入力
   - APIキーは [console.anthropic.com](https://console.anthropic.com) で取得
   - キーはブラウザのlocalStorageに保存されるので次回以降は不要
3. デイリーレポート(.xlsx)をアップロード
4. バナー画像をアップロード（複数可）
5. 「全バナーを分析」ボタンで分析開始

## ローカルで動かす場合

```bash
npm install
npm run dev
```
