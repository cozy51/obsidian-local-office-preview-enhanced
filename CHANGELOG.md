# Changelog

## 1.1.1

### Fixed
- 表示言語「自動」で、Obsidian を日本語で使っていても英語になる場合がある問題を修正。新しい Obsidian（1.12 で確認）は言語を明示的に選んでいないと OS の言語に従い、その場合 localStorage に言語が保存されないため。Obsidian の `getLanguage()` API（1.8.0 以降）で判定し、古いバージョンでは従来どおり localStorage を参照する。

## 1.1.0

### Added
- 日本語表示に対応。設定に「Language / 表示言語」（自動 / English / 日本語、既定は自動）を追加。設定画面、ツールバー、ステータス、エラーメッセージと対処方法、通知、コマンド名を翻訳。「自動」は Obsidian の言語設定に従う。言語を変更すると設定画面と開いているプレビューに即時反映（コマンド名は再起動後）。

## 1.0.0 (Local Office Preview Enhanced)

Local Office Preview 0.2.3 をベースにした派生版の初回リリース。

### Added
- `.xlsm`（マクロ有効 Excel ブック）の閲覧に対応。`.xlsx` と同じ高速プレビュー、シート切り替え、Copy Text、PDF Preview を利用可能。VBA は解凍・実行しない。
- OneDrive のファイルオンデマンドへの配慮: 非同期読み込み、取得中の表示、120 秒のタイムアウト（自動リトライなし）、原因と対処方法の表示、手動の Retry ボタン。
- 破損・空・暗号化ファイル、不正な XML の判別とエラーメッセージ。
- エラー原因のコンソールログ出力（`[local-office-preview-enhanced]`）。
- 自動結合テスト（`npm test`）。

### Security
- LibreOffice 変換を専用の一時プロファイルで実行（マクロ実行無効、マクロセキュリティ最高、VBA を実行可能コードとして読み込まない、リンク更新なし、読み込み時の再計算なし）。
- Microsoft Office / WPS（COM）変換でマクロを強制無効化（`AutomationSecurity = 3`）、イベント無効、外部リンク更新なし（`UpdateLinks = 0`）。`.xlsm` はマクロを無効化できないアプリでは変換しない。
- 変換用の一時ファイルを変換後に削除。中断で残った一時ファイルと 30 日以上前のキャッシュ PDF を起動時に削除。

### Fixed
- ふりがな（`rPh`）がセルの文字列に連結されて表示される問題。
- 空行を含むシートで Copy Text が失敗する問題。
- PDF 変換前に元ファイルを同期 API でコピーしていたため、取得待ちで UI が固まる可能性があった問題。
- 同じファイルの PDF 変換が同時に実行され、作業ディレクトリが競合する可能性があった問題。

### Changed
- プラグイン ID / 名称 / ビュー種別 / 一時フォルダ名を `local-office-preview-enhanced` に変更（オリジナル版と共存インストール可能。ただし拡張子は先に読み込まれた方が登録する）。
- 大きなシートは表示行数の上限までだけを解析し、シートは選択時に解析するよう変更（表示内容は同じ）。

---

以下はオリジナル版 Local Office Preview の履歴です。

## 0.2.3

- Removed the redundant settings tab heading to match Obsidian community review guidance.

## 0.2.2

- Renamed the settings heading to avoid repeating the plugin name in Obsidian's settings UI.

## 0.2.1

- Changed DOCX preview to a local text extractor to reduce bundled code and simplify community review.
- Fixed the settings heading to use Obsidian's `Setting#setHeading()` API.
- Removed unused build dependencies and helper code reported by automated review.

## 0.2.0

- Added `Copy Text` for extractable text in TXT/LOG, XLSX, DOCX, PPTX, and PPSX files.
- Made preview content selectable where the underlying renderer supports text selection.
- Added fast DOCX preview.
- Improved PPT/legacy Office PDF preview caching and automatic rendering.

## 0.1.0

- Initial local read-only preview for PPT, Excel, Word, TXT, and LOG files.
- Added fast XLSX table preview.
- Added local PDF conversion for PowerPoint, legacy Excel, and legacy Word.
- Added WPS Office and Microsoft Office fallback conversion on Windows.
