# Next Stage Study Tracker (v4 自動同期版)

Googleスプレッドシート（GAS WebアプリAPI）とGitHub＋Netlify自動デプロイに対応した、Next Stage 学習トラッカーです。

## セットアップ手順（初回のみ・約5分）

### 1. Googleスプレッドシート側（データ・解説の自動反映）
1. Googleドライブの `Next Stage｜英語アプリDB` を開く
2. 上部メニュー **「拡張機能」→「Apps Script」** を開く
3. このフォルダ内の `Code.gs` の中身をすべて貼り付けて保存（Ctrl + S）
4. 右上 **「デプロイ」→「新しいデプロイ」** → 種類で **「ウェブアプリ」** を選択
   - 次のユーザーとして実行：**自分**
   - アクセスできるユーザー：**全員**
5. 発行された **ウェブアプリURL**（`https://script.google.com/macros/s/.../exec`）をコピー

### 2. GitHub ＋ Netlify 側（アプリ本体の自動デプロイ）
1. GitHub で新しいリポジトリ（例：`nextstage-study-tracker`、Private でも OK）を作成
2. このフォルダ内の全ファイル（`index.html`, `manifest.json`, `icon-192.png`, `icon-512.png`, `apple-touch-icon.png`, `Code.gs`, `README.md`）をアップロード
3. Netlify の対象サイト設定 → **Build & deploy → Link repository** から作成した GitHub リポジトリを連携（ビルドコマンド不要・Publish directory は空欄または `.`）

### 3. アプリ側でURLを登録（1回だけ）
1. Netlify のアプリを開き、左メニュー **「データ管理」** → **「Googleスプレッドシート自動同期」** にコピーしたURLを貼り付け
2. **「設定を保存して初回同期」** を押すと、今の学習履歴・解説データがすべてスプレッドシートへ自動登録されます！

## 今後の使い方
- **解説追加・問題修正**：Gemini に「Q330の解説を追加して」と頼むだけでスプレッドシートが直接更新され、アプリを開けば即反映されます。
- **画面・機能の改修**：Gemini に修正を頼み、更新された `index.html` を GitHub に反映すると Netlify が数十秒で自動公開します。
