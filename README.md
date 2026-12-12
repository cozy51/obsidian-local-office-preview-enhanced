# Local Office Preview Enhanced

Obsidian 用の閲覧専用 Office プレビュープラグインです。[tndgyq/local-office-preview](https://github.com/tndgyq/local-office-preview)（Local Office Preview 0.2.3）をベースに、**マクロ有効 Excel ブック（`.xlsm`）** を Obsidian 内で閲覧できるように拡張しました。オリジナル版の操作性・デザイン・設定・機能はそのまま維持しています。

- プラグイン ID: `local-office-preview-enhanced`
- 対象: Obsidian デスクトップ版（Windows / macOS）、minAppVersion 1.5.0
- 閲覧専用（元ファイルは変更しません。VBA マクロは実行しません）

> English summary: A fork of "Local Office Preview" that adds read-only preview of macro-enabled Excel workbooks (`.xlsm`) without running macros, plus safer PDF conversion and clearer handling of OneDrive online-only files. Everything else works like the original plugin.

## 対応ファイル形式

| 種類 | 拡張子 | 既定のプレビュー |
| --- | --- | --- |
| PowerPoint | `.ppt` `.pptx` `.pps` `.ppsx` | ローカルで一時 PDF に変換して表示 |
| Excel | `.xlsx` **`.xlsm`（追加）** | 高速テーブルプレビュー（`PDF Preview` ボタンで PDF 表示も可） |
| Excel（旧形式） | `.xls` | PDF プレビュー |
| Word | `.docx` | 高速テキストプレビュー |
| Word（旧形式） | `.doc` | PDF プレビュー |
| テキスト | `.txt` `.log` | テキスト表示 |

- 拡張子の大文字・小文字は区別しません（`.XLSM` `.Xlsm` なども同じく表示されます。Obsidian 本体が拡張子を小文字に正規化するため）。
- `.xlsm` は `.xlsx` と同じ高速プレビュー・シート切り替え・`Copy Text`・`PDF Preview` に対応します。
- ファイルエクスプローラーへの表示、クリックでのプレビュー、内部リンク（`[[ファイル名.xlsm]]`）からのオープンに対応します。

## オリジナル版との差分

### 追加
- `.xlsm` を対応拡張子に追加（Obsidian への拡張子登録、ファイル種別判定、高速プレビュー、Copy Text、PDF 変換、Desktop Office 変換スクリプトのすべてで `.xlsx` と同じ経路を通るように対応）。
- OneDrive のファイルオンデマンド（オンラインのみのファイル）への配慮
  - 読み込みはすべて非同期で行い、時間がかかる場合は「Waiting for the file to become available...」と読み込み中であることを表示します。
  - 読み込みは 120 秒でタイムアウトし、自動リトライは行いません。エラー画面の `Retry` ボタンで手動再試行できます。
  - 読み込みに失敗した場合は、原因（ファイルが見つからない／アクセス拒否／ロック中／クラウドからの取得失敗／タイムアウト／空ファイル）と対処方法を表示します。
- 破損ファイル・暗号化（パスワード付き）ブック・空ファイル・不正な XML を判別し、原因と対処方法を表示します。
- **日本語表示**（v1.1.0）: 設定の「Language / 表示言語」で「自動（Obsidian に合わせる）」「English」「日本語」を選べます。設定画面、ツールバー、ステータス表示、エラーメッセージと対処方法、通知、コマンド名が日本語になります。既定は「自動」で、Obsidian を日本語で使っている場合は日本語で表示されます。
- エラーの原因を開発者コンソール（`Ctrl+Shift+I` / `Cmd+Option+I`）に `[local-office-preview-enhanced]` 付きで出力します。

### 安全性の強化
- LibreOffice での PDF 変換は、プラグイン専用の一時プロファイル（マクロ実行無効・マクロセキュリティ最高・VBA を実行可能コードとして読み込まない・外部リンク更新なし・読み込み時の再計算なし）で実行します。ユーザーが普段使う LibreOffice の設定には影響しません。
- Windows の Microsoft Office / WPS（COM）での変換時は、マクロを強制無効化（`AutomationSecurity = 3`）し、イベント無効・外部リンク更新なし・読み取り専用で開きます。`.xlsm` ではマクロを無効化できないアプリは使用しません。
- 変換用の一時コピーと変換作業ディレクトリは変換後に必ず削除します。中断で残った一時ファイルと 30 日以上前のキャッシュ PDF は起動時に削除します。
- 同じファイルの PDF 変換が重複して走らないようにし、LibreOffice の変換は 1 件ずつ順番に実行します。

### 不具合修正・改善（`.xlsx` にも効果あり）
- 日本語の Excel で入力した文字列に付くふりがな（`rPh`）がセルの値に連結されて表示される問題を修正（例: 「東京トウキョウ」→「東京」）。
- 空行を含むシートで `Copy Text` が失敗する問題を修正。
- 大きなシートでは表示行数の上限までだけを解析するようにし、表示を高速化（50,000 行 × 20 列のブックで Chromium 上約 12 秒 → 約 1 秒）。シートは選択時に解析します。
- 元ファイルを同期 API で読み込んでいた箇所（PDF 変換前のコピー）を非同期化し、取得待ちで Obsidian が固まらないようにしました。

### 変更していないもの
- 画面構成、ツールバー（`Copy Text` / `PDF Preview` / シート選択 / `Refresh PDF`）、コマンド、既存の設定項目と既定値（英語表示時の文言もオリジナル版と同じ）。
- 表示できる書式の範囲（セルの値のみ。結合セルは左上のセルに値を表示）。

## インストール方法（手動）

1. [Releases](https://github.com/cozy51/obsidian-local-office-preview-enhanced/releases) から最新版の `main.js`、`manifest.json`、`styles.css` をダウンロードします（同梱の zip を展開しても同じです）。
2. Vault 内に次のフォルダを作成し、3 つのファイルを配置します。

   ```text
   <Vault>/.obsidian/plugins/local-office-preview-enhanced/
     main.js
     manifest.json
     styles.css
   ```

3. Obsidian を再起動するか、設定 → コミュニティプラグイン で再読み込みし、`Local Office Preview Enhanced` を有効にします。

Windows では、ビルド後に `scripts/install-to-vault.ps1 -VaultPath <Vaultのパス>` でもコピーできます。

### オリジナル版との同時有効化について（重要）

Obsidian では 1 つの拡張子を 1 つのプラグインしか登録できません。オリジナルの **Local Office Preview と同時に有効化すると、先に読み込まれた方が `.xlsx` `.docx` `.pptx` などの拡張子を取得**し、もう一方はその拡張子を登録できません（コンソールに警告が出ます。エラーで停止はしません）。どちらが先に読み込まれるかは保証されないため、**オリジナル版は無効化（またはアンインストール）してから本プラグインを有効化してください**。

## 設定方法

設定 → コミュニティプラグイン → Local Office Preview Enhanced（オリジナル版の 3 項目に「表示言語」を追加しています）。

| 設定 | 説明 | 既定値 |
| --- | --- | --- |
| Language / 表示言語 | 表示言語。「自動」は Obsidian の表示言語に合わせます（Obsidian 1.8.0 以降は Obsidian の `getLanguage()` で判定。言語を選んでいない場合に OS の言語で表示されているときも同じ言語になります）。変更すると設定画面と開いているプレビューにすぐ反映されます（コマンド名は Obsidian の再起動後に反映）。 | 自動 |
| LibreOffice soffice path | `soffice` / `soffice.exe` のフルパス。空欄なら自動検出します。PDF 変換に失敗する場合に設定してください。 | 空欄 |
| Excel fast preview row limit | 高速プレビューで表示する最大行数 | 300 |
| Excel fast preview column limit | 高速プレビューで表示する最大列数 | 80 |

自動検出するパスの例:

```text
C:\Program Files\LibreOffice\program\soffice.exe
/Applications/LibreOffice.app/Contents/MacOS/soffice
```

`.xlsx` / `.xlsm` の高速プレビューと `.docx` のテキストプレビューは LibreOffice 不要です。PowerPoint、`.xls`、`.doc` と Excel の PDF プレビューには LibreOffice（Windows では Microsoft Office / WPS Office も可）が必要です。

設定はプラグイン ID ごとに保存されるため、オリジナル版の設定は引き継がれません。必要に応じて同じ値を設定してください。

## OneDrive 利用時の注意事項

Vault を OneDrive 上に置き、ファイルオンデマンドを使っている場合:

- **ローカルに実体があるファイル**は通常どおりすぐに表示されます。
- **オンラインのみのファイル**は、プラグインがファイルを読み込むと OS（OneDrive）がダウンロードを開始します。取得が完了すると自動的にプレビューされます。2 秒以上かかる場合は読み込み中のメッセージを表示します。
- **120 秒以内に取得できない場合**や、OneDrive が停止・オフライン・一時停止中などで取得できない場合は、原因と対処方法を表示します。自動リトライは行いません。対処後に `Retry` を押してください。
- 確実に表示したいファイル・フォルダは、エクスプローラー（Windows）で右クリック →「このデバイス上に常に保持する」、Finder（macOS）で「ダウンロードを維持」などを選び、ローカルに保持しておくことをおすすめします。
- タイムアウト後も OS 側のダウンロードは続く場合があります（OS の読み込み処理は途中で取り消せないため）。完了後に `Retry` を押せば表示されます。
- PDF キャッシュは OS の一時フォルダに保存され、Vault（OneDrive）には書き込みません。

## 既知の制限事項

- 高速プレビューはセルの値（文字列・数値・真偽値・数式の計算済みの値）のみを表示します。フォント・色・罫線・表示形式（日付はシリアル値で表示）・図形・グラフ・画像は表示しません（オリジナル版と同じ）。レイアウトが重要な場合は `PDF Preview` を使ってください。
- 結合セルは左上のセルに値を表示し、セルの結合自体は再現しません（オリジナル版と同じ）。
- パスワード付き（暗号化）ブックは高速プレビューできません。
- 日本語表示でも、Excel のシート名・セルの内容・LibreOffice が出力するエラー詳細はそのまま表示します。
- `Copy Text` はシート全体を解析するため、非常に大きなシートでは時間がかかります。
- PDF 変換は LibreOffice、または Windows の Microsoft Office / WPS が必要です。WPS など、マクロを無効化できない COM アプリは `.xlsm` の変換に使用しません。
- PDF 変換時は外部リンクを更新せず、数式も再計算しないため、PDF にはファイルに保存されている計算済みの値が表示されます。
- 埋め込み（`![[file.xlsm]]`）によるノート内表示は、オリジナル版同様に未対応です。
- OneDrive の「オンラインのみ」状態は OS の API で直接判定していません。読み込みにかかる時間とエラー内容から判断して表示しています。

## 動作確認

自動テスト（`npm test`）は、実際のプラグインコード（`main.ts`）を Obsidian API のスタブと jsdom 上で動かし、LibreOffice 24.2 による実際の PDF 変換も行う結合テストです（Linux コンテナ上で実行）。大容量ファイルのテストは Playwright の Chromium（Obsidian/Electron と同系のエンジン）で実行します。

| 項目 | 結果 |
| --- | --- |
| 通常の .xlsm | 自動テスト済み |
| VBA マクロを含む .xlsm（表示・PDF 変換時にマクロを実行可能コードとして読み込まないこと） | 自動テスト済み |
| 複数シート（切り替え） | 自動テスト済み |
| 結合セル（左上セルに値） | 自動テスト済み |
| 日本語ファイル名・日本語フォルダ名 | 自動テスト済み |
| 空白・特殊文字を含むファイル名 | 自動テスト済み |
| 大容量（50,000 行 × 20 列、約 3.7MB） | 自動テスト済み（Chromium 上で約 1 秒） |
| 破損ファイル（切り詰め・ランダム・空・暗号化・不正 XML） | 自動テスト済み |
| 拡張子の大文字（`.XLSM`） | 自動テスト済み |
| 日本語表示（設定・プレビュー・エラー・コマンド名、「自動」での言語判定） | API スタブ上で自動テスト済み。**実機の Obsidian では未確認** |
| 既存形式の回帰（xlsx / xls / docx / doc / pptx / ppt / txt / log、設定、コマンド） | 自動テスト済み |
| プラグインの有効化・無効化・再起動（設定の引き継ぎ） | API スタブ上で自動テスト済み。**実機の Obsidian では未確認** |
| OneDrive 上のファイル／ローカルにダウンロードされていないファイル | 遅延・タイムアウト・各種 OS エラーを模擬して自動テスト済み。**実際の OneDrive（Windows / macOS）では未確認** |
| Windows / macOS 実機での動作、Microsoft Office / WPS（COM）による PDF 変換 | **未確認** |
| 実機の Obsidian アプリ上での表示・操作 | **未確認** |

## 開発

```bash
npm install
npm run build
npm test
```

テストには Python 3（`xlsxwriter`、`python-pptx`）と LibreOffice が必要です。

## クレジット

- オリジナル: [Local Office Preview](https://github.com/tndgyq/local-office-preview) by **tndgyq**（MIT License）。本プラグインのコードの大部分はオリジナル版に基づいています。
- テスト用の VBA プロジェクト（`test/fixtures/vbaProject.bin`）は [XlsxWriter](https://github.com/jmcnamara/XlsxWriter)（BSD-2-Clause）のサンプルです。
- 依存ライブラリについては `THIRD_PARTY_NOTICES.md` を参照してください。

## ライセンス

MIT License。オリジナル版の著作権表示を `LICENSE` に保持しています。
