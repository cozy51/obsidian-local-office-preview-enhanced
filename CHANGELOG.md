# Changelog

## 1.3.0

### Added
- ノートに埋め込んだ PDF（`![[ファイル名.pdf]]`、Obsidian 標準の PDF 埋め込み）のツールバーに「Obsidian で開く」（Ctrl/Cmd+クリックで新しいタブ）と「既定のアプリで開く」ボタンを追加（「…」ボタンの左）。設定「PDF の埋め込みに開くボタンを表示」（既定オン）でオフにできる。Obsidian の PDF 埋め込み自体は置き換えず、ボタンを追加するだけ（`pdf-embed-actions.ts`）。

### Changed
- 「既定のアプリで開く」で Obsidian の確認ダイアログ（Open file in another app?）を出さずにすぐ開くようにした（Electron の `shell.openPath` を直接使用）。開いた先のアプリ（Excel など）の保護ビューやマクロ設定はそのまま適用される。使えない環境では従来どおり Obsidian の方法で開く。

## 1.2.1

### Changed
- 埋め込みプレビューのツールバーをファイルの種類ごとに色分けし、PDF の埋め込みと区別しやすくした（Excel: 緑、Word: 青、PowerPoint: オレンジ）。ツールバー左にアプリ名のバッジ（Excel / Word / PowerPoint）を表示し、左端と下端に同じ色の線を付けた。ライト・ダークテーマの両方に対応。

## 1.2.0

### Added
- ノート内の埋め込みプレビュー: `![[ファイル名.xlsx]]`（`.xlsm` `.xls` `.docx` `.doc` `.pptx` `.ppt` `.pps` `.ppsx` も）を PDF に変換してノート内に表示。閲覧モードとライブプレビューに対応。ページ切り替え、ページ番号入力、拡大・縮小・幅に合わせる、スクロール、表示高さ（設定・`|300`・`#height=300`）、`#page=n`、折りたたみ・展開、Obsidian で開く／既定のアプリで開く、再変換、エラー表示と再試行。
- Microsoft Office（Excel / Word / PowerPoint）による PDF 変換（Windows、COM オートメーションの `ExportAsFixedFormat`）。インストールを自動検出。
- 設定「PDF 変換エンジン」（自動 / Microsoft Office / LibreOffice、既定は自動）。自動は Microsoft Office を優先し、使えない場合は LibreOffice。どちらも使えない場合は導入方法を含むエラーを表示。macOS は LibreOffice。
- 設定「埋め込みプレビューの高さ」（既定 500px）と「PDF キャッシュ」（保存先・サイズの表示と削除ボタン）。

### Performance
- 埋め込みは画面内に入ったときに変換（遅延読み込み）。PDF は表示中のページだけ描画し、離れたページは破棄。
- 変換済み PDF を Vault 外にキャッシュし、元ファイルのパス・更新日時・サイズ・変換エンジンで有効性を判定。同じファイルへの同時要求は 1 回の変換に集約。PDF 変換の同時実行数を 1 に制限、120 秒でタイムアウト。失敗したファイルは 5 分間自動では再変換しない。

### Security
- Microsoft Office 変換: 一時コピーを読み取り専用で開き保存しない、開く前にマクロを強制無効化（確認できなければ中止）、外部リンク・フィールドを更新しない、保護ビューを解除しない（インターネットから取得したファイルは Office で変換しない）、画面・ダイアログを表示しない、変換で起動したプロセスだけを終了、起動中のユーザーの Office に影響を与えない（PowerPoint は設定を戻し、自分で起動した場合のみ終了）。

### Changed
- オリジナル版との同期を考慮し、Microsoft Office 変換（`office-com.ts`）、埋め込みプレビュー（`embed.ts`）、同時実行制限（`concurrency.ts`）を独立したモジュールとして追加。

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
