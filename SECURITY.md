# Security Notes

Local Office Preview Enhanced is designed for local, read-only preview. It is derived from Local Office Preview by tndgyq.

## What the plugin does

- Reads supported files from the current Obsidian vault.
- Parses Excel `.xlsx` and `.xlsm` workbooks locally with a lightweight read-only XML parser for fast preview. Only XML parts are decompressed; the VBA project (`xl/vbaProject.bin`), images and embedded objects are never extracted or executed.
- Extracts Word `.docx` text locally from the document XML for fast preview and copying.
- Runs local LibreOffice `soffice` for PPT, legacy Word, legacy Excel, and optional Excel PDF previews.
- On Windows, can use Microsoft Office (Excel / Word / PowerPoint) through COM automation as a PDF exporter (`office-com.ts`, selectable in settings; preferred by "Auto" when installed), and WPS Office / Office COM as a legacy fallback.
- Renders converted PDFs of embedded Office files (`![[file.xlsx]]`) inside notes with Obsidian's bundled pdf.js (`isEvalSupported: false`).
- Writes temporary generated PDFs to the operating system temp directory.

## Macro and external-content protection

- The source file is copied to a temporary directory and only the copy is given to the converter. The original file is never opened for writing and its extension is never changed.
- LibreOffice runs with a dedicated temporary user profile (`<temp>/local-office-preview-enhanced/libreoffice-profile`) that sets:
  - `DisableMacrosExecution = true`, `MacroSecurityLevel = 3` (very high)
  - VBA import `Load = false`, `Executable = false` for Calc/Writer (VBA is not imported as runnable code)
  - Link update on load: never (Calc and Writer)
  - Formula recalculation on load: never (cached values are used; functions such as `WEBSERVICE` are not re-evaluated)
  - `BlockUntrustedRefererLinks = true`
- Microsoft Office / WPS COM export sets `AutomationSecurity = 3` (force-disable macros), disables events, opens workbooks read-only with `UpdateLinks = 0`. For `.xlsm`, an application whose macros cannot be force-disabled is skipped.
- Microsoft Office engine (Windows):
  - Opens only a temporary copy, read-only, with a random password so password-protected files fail instead of prompting; never saves (`Close(false)` / `wdDoNotSaveChanges`).
  - Sets `AutomationSecurity = msoAutomationSecurityForceDisable (3)` before opening and verifies it; otherwise the conversion is refused. Excel events are disabled.
  - Does not update links or data: Excel `UpdateLinks = 0`, `AskToUpdateLinks = false`; Word `UpdateLinksAtOpen`, `UpdateFieldsAtPrint`, `UpdateLinksAtPrint` off (restored afterwards).
  - Does not bypass Protected View: files with an Internet/Restricted zone mark (`Zone.Identifier`, ZoneId >= 3) are not converted with Office.
  - Hides windows and alerts. Excel/Word: only a newly started instance is used and quit; if an already running instance is returned, nothing is changed and the conversion is skipped. PowerPoint attaches to a running instance by design: only the presentation that was opened is closed, changed settings are restored, and PowerPoint is quit only if the conversion started it.
  - A process the conversion started that does not exit, or exceeds the 120 s timeout, is terminated by its process id. Other Office processes are never terminated.
- Temporary input copies and converter work directories are deleted after every conversion. Leftovers from interrupted conversions and cached PDFs older than 30 days are removed at startup.

## Opening files in other applications

"Open in default app" (Office inline previews and PDF embeds) opens the original file with Electron's `shell.openPath`, without Obsidian's "Open file in another app?" confirmation, because the user asked for it explicitly with the button. The external application's own protections (for example Excel's Protected View and macro settings) still apply. The plugin never opens files in other applications automatically.

## What the plugin does not do

- It does not make network requests.
- It does not upload files.
- It does not write converted PDFs into the vault.
- It does not modify Office documents.
- It does not execute VBA macros.

## Remaining risk

Any Obsidian community plugin runs with local plugin permissions. Office conversion also depends on LibreOffice, WPS Office, or Microsoft Office handling the input document; for example, Excel data connections follow the Office Trust Center settings. Only preview files from sources you trust.
