// UI messages for Local Office Preview Enhanced (English / Japanese).
// Placeholders are written as {name} and filled by t().

import * as obsidian from "obsidian";

export type LanguageSetting = "auto" | "en" | "ja";
export type Locale = "en" | "ja";

const en = {
  // Commands and notices
  commandRefresh: "Refresh current preview",
  commandClearCache: "Clear temporary PDF cache",
  noticeCacheCleared: "{plugin} cache cleared.",
  noticeNoCopyableText: "No copyable text found.",
  noticeCopied: "Copied preview text.",
  noticeOpenFailed: "Could not open the file in its default application: {message}",

  // Toolbar
  buttonCopyText: "Copy Text",
  buttonCopying: "Copying...",
  buttonPdfPreview: "PDF Preview",
  buttonRefreshPdf: "Refresh PDF",
  buttonRetry: "Retry",

  // Status line and body
  unsupportedFileType: "Unsupported file type: {extension}",
  statusText: "Text preview: {path}",
  statusWaitingForFile: "Waiting for file: {path}",
  statusCopied: "Copied text: {path}",
  statusCopyFailed: "Copy failed: {message}",
  statusExcel: "Excel fast preview: {path}",
  statusDocx: "DOCX text preview: {path}",
  statusLoadingCachedPdf: "Loading cached PDF: {path}",
  statusConverting: "Converting: {path}",
  statusPdf: "PDF preview: {name}",
  statusPreviewFailed: "Preview failed",
  waitingTitle: "Waiting for the file to become available...",
  waitingCloud: "This file looks like it is in OneDrive or another cloud folder. If it is online-only, the OS is downloading it now. The preview gives up after {seconds} seconds.",
  waitingSlow: "Reading the file is taking longer than usual. The preview gives up after {seconds} seconds.",
  waitingPdf: "Waiting for the file to become available... If it is online-only in OneDrive, the OS is downloading it now. The preview gives up after {seconds} seconds.",
  loadingWorkbook: "Loading workbook...",
  loadingDocx: "Loading DOCX preview...",
  loadingCachedPdf: "Loading cached PDF preview...",
  convertingPdf: "Converting locally to PDF...",
  noVisibleSheets: "This workbook has no visible sheets.",
  sheetNotFound: "Selected sheet could not be found.",
  sheetInfo: "{sheet} · showing {visible}/{total} rows · {columns} columns",
  noExtractableText: "(No extractable text found.)",
  copyUnsupported: "Copy Text currently supports TXT, LOG, XLSX, XLSM, DOCX, PPTX, and PPSX. Legacy DOC/XLS/PPT can still be copied from the PDF viewer when text selection is available.",
  previewFailed: "Preview failed.",
  converterHint: "For PPT, Word, legacy .xls, and Excel PDF preview, install LibreOffice, set the full soffice.exe path in plugin settings, or use WPS/Microsoft Office on Windows.",

  // PDF conversion
  pdfFailed: "Could not create a PDF preview.",
  pdfFailedHint: "Install LibreOffice, set the soffice.exe path in plugin settings, or use WPS/Microsoft Office on Windows.",

  // Settings
  settingLanguage: "Language",
  settingLanguageDesc: "Display language of this plugin. \"Auto\" follows Obsidian's language. Command names change after restarting Obsidian.",
  languageAuto: "Auto (follow Obsidian)",
  settingSofficePath: "LibreOffice soffice path",
  settingSofficePathDesc: "Leave empty to auto-detect. Set the full path if PDF conversion fails.",
  settingRowLimit: "Excel fast preview row limit",
  settingRowLimitDesc: "Limits rows rendered in Obsidian for performance.",
  settingColumnLimit: "Excel fast preview column limit",
  settingColumnLimitDesc: "Limits columns rendered in Obsidian for performance.",
  settingsFooter: "The plugin is read-only, does not make network requests, and stores PDF previews in the system temp directory instead of your vault.",

  // File access problems
  errorTimeout: "Reading the file did not finish within {seconds} seconds.",
  errorMissing: "The file was not found on disk.",
  errorDenied: "Access to the file was denied.",
  errorBusy: "The file is locked by another program.",
  errorCloud: "The operating system could not provide the file contents.",
  errorOther: "The file could not be read.",
  errorEmptyFile: "The file is empty (0 bytes).",
  keepOnDeviceMac: "In Finder, right-click the file and choose \"Keep Downloaded\" (or \"Always Keep on This Device\")",
  keepOnDeviceWin: "In File Explorer, right-click the file and choose \"Always keep on this device\"",
  cloudSteps: "Make sure OneDrive is running, signed in and online, and that syncing is not paused. {keepOnDevice}, wait until the download finishes, then press Retry.",
  hintTimeoutCloud: "The file may still be downloading from OneDrive, or OneDrive may be offline or paused. {cloudSteps}",
  hintTimeoutLocal: "The disk or network drive did not respond in time. Check that the drive is available, then press Retry.",
  hintMissingCloud: "The file may have been moved, renamed or deleted by OneDrive synchronization. Check the file in File Explorer/Finder and wait for OneDrive to finish syncing.",
  hintMissingLocal: "The file may have been moved, renamed or deleted outside Obsidian.",
  hintDeniedCloud: "OneDrive or the operating system blocked access to the file. {cloudSteps}",
  hintDeniedLocal: "Check the file permissions, and that no security software is blocking Obsidian.",
  hintBusy: "Close the file in Excel or other programs (or wait for OneDrive to finish syncing it), then press Retry.",
  hintCloudCloud: "The online-only file could not be downloaded. {cloudSteps}",
  hintCloudLocal: "The disk, network drive or cloud provider reported an I/O error. Check that the storage is available, then press Retry.",
  hintEmptyCloud: "The file has no content yet. It may not be synchronized by OneDrive. Wait for synchronization to finish, then press Retry.",
  hintEmptyLocal: "The file has no content.",
  hintOtherLocal: "Check that the file can be opened in its native application, then press Retry.",

  // Workbook format problems
  workbookMissingEntry: "Missing XLSX entry: {entry}",
  workbookMissingEntryHint: "The file is not a complete Excel workbook. It may be corrupted, partially synced, or saved in a different format.",
  workbookMalformedXml: "The file contains malformed XML.",
  workbookMalformedXmlHint: "The file may be corrupted or incompletely synced. Open it in Excel to repair it, or wait until synchronization finishes and press Retry.",
  workbookEmpty: "The file is empty (0 bytes).",
  workbookEmptyHint: "If the file is stored in OneDrive, it may not be synchronized yet. Wait for synchronization to finish, or re-save the file in Excel, then press Retry.",
  workbookEncrypted: "The file is not an Office Open XML (ZIP) workbook. It is probably password-protected (encrypted) or a legacy .xls file with a different extension.",
  workbookEncryptedHint: "Fast preview cannot read encrypted workbooks. Remove the password in Excel, or use PDF Preview if the file is a renamed legacy workbook.",
  workbookUnreadable: "The file could not be read as an Excel workbook ({detail}).",
  workbookUnreadableHint: "The file may be corrupted or incompletely downloaded. Check that it opens in Excel; if it is stored in OneDrive, wait for synchronization to finish and press Retry.",

  // PDF engines
  officeProtectedView: "The file has an Internet zone mark (downloaded file), so Microsoft Office would open it in Protected View. Protected View is not bypassed. Unblock the file in its Properties if you trust it, or use LibreOffice.",
  officeNotInstalled: "Microsoft {app} is not installed or not registered for automation.",
  officeOnlyWindows: "Microsoft Office conversion is only available on Windows.",
  officeOnlyWindowsChooseOther: "Microsoft Office conversion is only available on Windows. Choose \"Auto\" or \"LibreOffice\" as the PDF conversion engine in the plugin settings.",
  officeTimeout: "Microsoft {app} did not finish within {seconds} seconds and was stopped.",
  libreOfficeNotFound: "LibreOffice (soffice) was not found.",
  noEngineWindows: "No PDF conversion engine is available. Install Microsoft Office (Excel / Word / PowerPoint) or LibreOffice. If LibreOffice is installed in a custom folder, set the soffice.exe path in the plugin settings.",
  noEngineOther: "No PDF conversion engine is available. Install LibreOffice (Microsoft Office conversion is only available on Windows). If it is installed in a custom location, set the soffice path in the plugin settings.",

  // Inline previews (embeds)
  embedNotLoaded: "The preview is created when this embed scrolls into view.",
  embedConverting: "Converting to PDF...",
  embedQueued: "Waiting for other conversions to finish...",
  embedWaitingForFile: "Waiting for the file to download...",
  embedLoadingPdf: "Loading PDF...",
  embedFailed: "Could not show the inline preview.",
  embedCollapse: "Collapse",
  embedExpand: "Expand",
  embedPrevPage: "Previous page",
  embedNextPage: "Next page",
  embedPageNumber: "Page number",
  embedZoomIn: "Zoom in",
  embedZoomOut: "Zoom out",
  embedFitWidth: "Fit width",
  embedOpenInObsidian: "Open in Obsidian (Ctrl/Cmd+click: new tab)",
  embedOpenExternal: "Open in default app",
  embedReload: "Convert again",

  // Settings (engine, embeds, cache)
  settingPdfEngine: "PDF conversion engine",
  settingPdfEngineDesc: "Used for PDF previews and inline previews. Auto uses Microsoft Office on Windows when available, otherwise LibreOffice.",
  engineAuto: "Auto",
  engineMsOffice: "Microsoft Office (Windows)",
  engineLibreOffice: "LibreOffice",
  engineStatusChecking: "Detecting Microsoft Office...",
  engineStatusNotWindows: "Microsoft Office conversion is only available on Windows; LibreOffice is used.",
  engineStatus: "Microsoft Office detection: {apps}",
  engineDetected: "available",
  engineNotDetected: "not found",
  settingEmbedHeight: "Inline preview height",
  settingEmbedHeightDesc: "Height in pixels of embedded Office previews (![[file.xlsx]]). A single embed can override it with ![[file.xlsx|600]] or ![[file.xlsx#height=600]].",
  settingPdfEmbedButtons: "Open buttons on PDF embeds",
  settingPdfEmbedButtonsDesc: "Adds \"Open in Obsidian\" and \"Open in default app\" buttons to the toolbar of embedded PDFs (![[file.pdf]]), like the Office inline previews.",
  settingCache: "PDF cache",
  settingCacheDesc: "Converted PDFs are cached outside the vault: {path}",
  settingCacheClear: "Clear cache",
  settingCacheSize: "Current size: {size}",
};

export type MessageKey = keyof typeof en;

const ja: Record<MessageKey, string> = {
  commandRefresh: "現在のプレビューを更新",
  commandClearCache: "一時PDFキャッシュを削除",
  noticeCacheCleared: "{plugin} のキャッシュを削除しました。",
  noticeOpenFailed: "既定のアプリでファイルを開けませんでした: {message}",
  noticeNoCopyableText: "コピーできるテキストが見つかりません。",
  noticeCopied: "プレビューのテキストをコピーしました。",

  buttonCopyText: "テキストをコピー",
  buttonCopying: "コピー中...",
  buttonPdfPreview: "PDFプレビュー",
  buttonRefreshPdf: "PDFを再生成",
  buttonRetry: "再試行",

  unsupportedFileType: "対応していないファイル形式です: {extension}",
  statusText: "テキストプレビュー: {path}",
  statusWaitingForFile: "ファイルの取得待ち: {path}",
  statusCopied: "テキストをコピーしました: {path}",
  statusCopyFailed: "コピーに失敗しました: {message}",
  statusExcel: "Excel 高速プレビュー: {path}",
  statusDocx: "DOCX テキストプレビュー: {path}",
  statusLoadingCachedPdf: "キャッシュ済みPDFを読み込み中: {path}",
  statusConverting: "変換中: {path}",
  statusPdf: "PDFプレビュー: {name}",
  statusPreviewFailed: "プレビューに失敗しました",
  waitingTitle: "ファイルが利用可能になるのを待っています...",
  waitingCloud: "このファイルは OneDrive などのクラウドフォルダーにあるようです。オンラインのみのファイルの場合、OS が現在ダウンロードしています。{seconds} 秒経っても取得できない場合は中止します。",
  waitingSlow: "ファイルの読み込みに通常より時間がかかっています。{seconds} 秒経っても読み込めない場合は中止します。",
  waitingPdf: "ファイルが利用可能になるのを待っています... OneDrive のオンラインのみのファイルの場合、OS が現在ダウンロードしています。{seconds} 秒経っても取得できない場合は中止します。",
  loadingWorkbook: "ブックを読み込み中...",
  loadingDocx: "DOCX プレビューを読み込み中...",
  loadingCachedPdf: "キャッシュ済みのPDFプレビューを読み込み中...",
  convertingPdf: "ローカルでPDFに変換中...",
  noVisibleSheets: "このブックには表示できるシートがありません。",
  sheetNotFound: "選択したシートが見つかりません。",
  sheetInfo: "{sheet} · {total} 行中 {visible} 行を表示 · {columns} 列",
  noExtractableText: "（抽出できるテキストがありません）",
  copyUnsupported: "テキストのコピーは TXT、LOG、XLSX、XLSM、DOCX、PPTX、PPSX に対応しています。旧形式の DOC/XLS/PPT は、PDF ビューアでテキストを選択できる場合はそこからコピーできます。",
  previewFailed: "プレビューに失敗しました。",
  converterHint: "PowerPoint、Word、旧形式 .xls、Excel の PDF プレビューには、LibreOffice をインストールしてプラグイン設定で soffice.exe のフルパスを指定するか、Windows では WPS / Microsoft Office を使用してください。",

  pdfFailed: "PDFプレビューを作成できませんでした。",
  pdfFailedHint: "LibreOffice をインストールしてプラグイン設定で soffice.exe のパスを指定するか、Windows では WPS / Microsoft Office を使用してください。",

  settingLanguage: "表示言語",
  settingLanguageDesc: "このプラグインの表示言語です。「自動」は Obsidian の言語設定に合わせます。コマンド名は Obsidian の再起動後に切り替わります。",
  languageAuto: "自動（Obsidian に合わせる）",
  settingSofficePath: "LibreOffice soffice のパス",
  settingSofficePathDesc: "空欄の場合は自動検出します。PDF 変換に失敗する場合はフルパスを指定してください。",
  settingRowLimit: "Excel 高速プレビューの最大行数",
  settingRowLimitDesc: "パフォーマンスのため、Obsidian に表示する行数を制限します。",
  settingColumnLimit: "Excel 高速プレビューの最大列数",
  settingColumnLimitDesc: "パフォーマンスのため、Obsidian に表示する列数を制限します。",
  settingsFooter: "このプラグインは閲覧専用で、ネットワーク通信を行いません。PDF プレビューは Vault ではなくシステムの一時フォルダーに保存します。",

  errorTimeout: "{seconds} 秒以内にファイルの読み込みが完了しませんでした。",
  errorMissing: "ファイルがディスク上に見つかりません。",
  errorDenied: "ファイルへのアクセスが拒否されました。",
  errorBusy: "ファイルが別のプログラムによってロックされています。",
  errorCloud: "OS がファイルの内容を取得できませんでした。",
  errorOther: "ファイルを読み込めませんでした。",
  errorEmptyFile: "ファイルが空です（0 バイト）。",
  keepOnDeviceMac: "Finder でファイルを右クリックして「ダウンロードを維持」（または「このデバイスに常に保持」）を選び",
  keepOnDeviceWin: "エクスプローラーでファイルを右クリックして「このデバイス上に常に保持する」を選び",
  cloudSteps: "OneDrive が起動・サインイン済みでオンラインであること、同期が一時停止されていないことを確認してください。{keepOnDevice}、ダウンロードの完了を待ってから「再試行」を押してください。",
  hintTimeoutCloud: "ファイルを OneDrive からダウンロード中か、OneDrive がオフラインまたは一時停止中の可能性があります。{cloudSteps}",
  hintTimeoutLocal: "ディスクまたはネットワークドライブが時間内に応答しませんでした。ドライブが利用可能か確認してから「再試行」を押してください。",
  hintMissingCloud: "OneDrive の同期によってファイルが移動・名前変更・削除された可能性があります。エクスプローラー／Finder でファイルを確認し、OneDrive の同期完了を待ってください。",
  hintMissingLocal: "Obsidian の外部でファイルが移動・名前変更・削除された可能性があります。",
  hintDeniedCloud: "OneDrive または OS がファイルへのアクセスをブロックしました。{cloudSteps}",
  hintDeniedLocal: "ファイルのアクセス権と、セキュリティソフトが Obsidian をブロックしていないかを確認してください。",
  hintBusy: "Excel などのプログラムでファイルを閉じる（または OneDrive の同期完了を待つ）と、「再試行」で表示できます。",
  hintCloudCloud: "オンラインのみのファイルをダウンロードできませんでした。{cloudSteps}",
  hintCloudLocal: "ディスク、ネットワークドライブ、またはクラウドプロバイダーで入出力エラーが発生しました。ストレージが利用可能か確認してから「再試行」を押してください。",
  hintEmptyCloud: "ファイルにまだ内容がありません。OneDrive で同期されていない可能性があります。同期の完了を待ってから「再試行」を押してください。",
  hintEmptyLocal: "ファイルに内容がありません。",
  hintOtherLocal: "ファイルが本来のアプリケーションで開けるか確認してから「再試行」を押してください。",

  workbookMissingEntry: "XLSX の必要な要素がありません: {entry}",
  workbookMissingEntryHint: "Excel ブックとして不完全です。破損しているか、同期が途中であるか、別の形式で保存されている可能性があります。",
  workbookMalformedXml: "ファイルに不正な XML が含まれています。",
  workbookMalformedXmlHint: "ファイルが破損しているか、同期が完了していない可能性があります。Excel で開いて修復するか、同期の完了を待ってから「再試行」を押してください。",
  workbookEmpty: "ファイルが空です（0 バイト）。",
  workbookEmptyHint: "OneDrive に保存されている場合、まだ同期されていない可能性があります。同期の完了を待つか、Excel で保存し直してから「再試行」を押してください。",
  workbookEncrypted: "Office Open XML（ZIP）形式のブックではありません。パスワードで保護（暗号化）されているか、拡張子だけが異なる旧形式の .xls ファイルの可能性があります。",
  workbookEncryptedHint: "暗号化されたブックは高速プレビューできません。Excel でパスワードを解除するか、旧形式のファイルの場合は「PDFプレビュー」を使用してください。",
  workbookUnreadable: "Excel ブックとして読み込めませんでした（{detail}）。",
  workbookUnreadableHint: "ファイルが破損しているか、ダウンロードが完了していない可能性があります。Excel で開けるか確認し、OneDrive に保存されている場合は同期の完了を待ってから「再試行」を押してください。",

  // PDF engines
  officeProtectedView: "このファイルにはインターネットゾーンの印（ダウンロードしたファイル）があるため、Microsoft Office では保護ビューで開かれます。保護ビューは解除しません。信頼できるファイルであれば、ファイルのプロパティで「許可する」にチェックするか、LibreOffice を使ってください。",
  officeNotInstalled: "Microsoft {app} がインストールされていないか、オートメーション用に登録されていません。",
  officeOnlyWindows: "Microsoft Office による変換は Windows でのみ利用できます。",
  officeOnlyWindowsChooseOther: "Microsoft Office による変換は Windows でのみ利用できます。プラグイン設定の「PDF 変換エンジン」で「自動」または「LibreOffice」を選んでください。",
  officeTimeout: "Microsoft {app} が {seconds} 秒以内に終了しなかったため停止しました。",
  libreOfficeNotFound: "LibreOffice（soffice）が見つかりません。",
  noEngineWindows: "利用できる PDF 変換エンジンがありません。Microsoft Office（Excel / Word / PowerPoint）または LibreOffice をインストールしてください。LibreOffice を独自のフォルダにインストールした場合は、プラグイン設定で soffice.exe のパスを指定してください。",
  noEngineOther: "利用できる PDF 変換エンジンがありません。LibreOffice をインストールしてください（Microsoft Office による変換は Windows でのみ利用できます）。独自の場所にインストールした場合は、プラグイン設定で soffice のパスを指定してください。",

  // Inline previews (embeds)
  embedNotLoaded: "画面内に表示されるとプレビューを作成します。",
  embedConverting: "PDF に変換しています...",
  embedQueued: "他の変換が終わるのを待っています...",
  embedWaitingForFile: "ファイルのダウンロードを待っています...",
  embedLoadingPdf: "PDF を読み込んでいます...",
  embedFailed: "埋め込みプレビューを表示できませんでした。",
  embedCollapse: "折りたたむ",
  embedExpand: "展開する",
  embedPrevPage: "前のページ",
  embedNextPage: "次のページ",
  embedPageNumber: "ページ番号",
  embedZoomIn: "拡大",
  embedZoomOut: "縮小",
  embedFitWidth: "幅に合わせる",
  embedOpenInObsidian: "Obsidian で開く（Ctrl/Cmd+クリックで新しいタブ）",
  embedOpenExternal: "既定のアプリで開く",
  embedReload: "再変換",

  // Settings (engine, embeds, cache)
  settingPdfEngine: "PDF 変換エンジン",
  settingPdfEngineDesc: "PDF プレビューと埋め込みプレビューに使います。「自動」は Windows で Microsoft Office が使えればそれを優先し、使えなければ LibreOffice を使います。",
  engineAuto: "自動",
  engineMsOffice: "Microsoft Office（Windows）",
  engineLibreOffice: "LibreOffice",
  engineStatusChecking: "Microsoft Office を検出しています...",
  engineStatusNotWindows: "Microsoft Office による変換は Windows でのみ利用できます。LibreOffice を使います。",
  engineStatus: "Microsoft Office の検出結果: {apps}",
  engineDetected: "利用可能",
  engineNotDetected: "見つかりません",
  settingEmbedHeight: "埋め込みプレビューの高さ",
  settingEmbedHeightDesc: "ノートに埋め込んだ Office ファイル（![[file.xlsx]]）のプレビューの高さ（ピクセル）です。個別に ![[file.xlsx|600]] や ![[file.xlsx#height=600]] で変更できます。",
  settingPdfEmbedButtons: "PDF の埋め込みに開くボタンを表示",
  settingPdfEmbedButtonsDesc: "ノートに埋め込んだ PDF（![[file.pdf]]）のツールバーに、Office の埋め込みプレビューと同じ「Obsidian で開く」「既定のアプリで開く」ボタンを追加します。",
  settingCache: "PDF キャッシュ",
  settingCacheDesc: "変換した PDF は Vault の外にキャッシュされます: {path}",
  settingCacheClear: "キャッシュを削除",
  settingCacheSize: "現在のサイズ: {size}",
};

const MESSAGES: Record<Locale, Record<MessageKey, string>> = { en, ja };

let currentLocale: Locale = "en";

/**
 * Returns Obsidian's display language ("ja", "en", ...).
 *
 * Obsidian 1.8.0+ exposes getLanguage(). It must be preferred: recent versions (e.g. 1.12)
 * follow the OS language when the user never picked one, and then nothing is stored in
 * localStorage. Older versions store an explicitly chosen language in localStorage under
 * "language" and otherwise use English.
 */
export function getObsidianLanguage(): string {
  const api = obsidian as unknown as { getLanguage?: () => string };
  try {
    if (typeof api.getLanguage === "function") {
      const language = api.getLanguage();
      if (typeof language === "string" && language) return language;
    }
  } catch (error) {
    console.warn("[local-office-preview-enhanced] getLanguage() failed; falling back to localStorage.", error);
  }
  try {
    return window.localStorage.getItem("language") || "en";
  } catch {
    return "en";
  }
}

function detectObsidianLocale(): Locale {
  return getObsidianLanguage().toLowerCase().startsWith("ja") ? "ja" : "en";
}

export function setLanguage(setting: LanguageSetting): Locale {
  currentLocale = setting === "auto" ? detectObsidianLocale() : setting;
  return currentLocale;
}

export function getLocale(): Locale {
  return currentLocale;
}

export function isLanguageSetting(value: unknown): value is LanguageSetting {
  return value === "auto" || value === "en" || value === "ja";
}

export function t(key: MessageKey, params: Record<string, string | number> = {}): string {
  const template = MESSAGES[currentLocale][key] ?? en[key];
  return template.replace(/\{(\w+)\}/g, (match, name: string) =>
    Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : match
  );
}
