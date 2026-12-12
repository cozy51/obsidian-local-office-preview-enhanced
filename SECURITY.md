# Security Notes

Local Office Preview Enhanced is designed for local, read-only preview. It is derived from Local Office Preview by tndgyq.

## What the plugin does

- Reads supported files from the current Obsidian vault.
- Parses Excel `.xlsx` and `.xlsm` workbooks locally with a lightweight read-only XML parser for fast preview. Only XML parts are decompressed; the VBA project (`xl/vbaProject.bin`), images and embedded objects are never extracted or executed.
- Extracts Word `.docx` text locally from the document XML for fast preview and copying.
- Runs local LibreOffice `soffice` for PPT, legacy Word, legacy Excel, and optional Excel PDF previews.
- On Windows, can use local WPS Office or Microsoft Office COM automation as a fallback PDF exporter.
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
- Temporary input copies and converter work directories are deleted after every conversion. Leftovers from interrupted conversions and cached PDFs older than 30 days are removed at startup.

## What the plugin does not do

- It does not make network requests.
- It does not upload files.
- It does not write converted PDFs into the vault.
- It does not modify Office documents.
- It does not execute VBA macros.

## Remaining risk

Any Obsidian community plugin runs with local plugin permissions. Office conversion also depends on LibreOffice, WPS Office, or Microsoft Office handling the input document. Only preview files from sources you trust.
