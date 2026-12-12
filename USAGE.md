# Usage

## Open files

Open a supported file from Obsidian's file explorer:

- `.ppt`, `.pptx`, `.pps`, `.ppsx`
- `.xls`, `.xlsx`, `.xlsm`
- `.doc`, `.docx`
- `.txt`, `.log`

## Excel

Excel `.xlsx` and `.xlsm` files open in fast preview mode by default. Macros in `.xlsm` files are never executed. The plugin reads the workbook locally and renders the selected sheet as a scrollable table.

Use the sheet selector in the toolbar to switch sheets.

Legacy `.xls` files use PDF preview.

Use `PDF Preview` when:

- merged cells or printed page layout matter
- charts need to be visible
- formatting is more important than quick data reading

## Word

DOCX files open in fast preview mode by default. The plugin renders them directly inside Obsidian without converting them to PDF.

Legacy `.doc` files use PDF preview.

## PPT

PPT and PPTX files are converted locally to temporary PDFs, then shown in Obsidian. With the default "Auto" engine, Windows uses Microsoft Office when it is installed and LibreOffice otherwise (then WPS Office / Office COM as before); macOS uses LibreOffice. Converted PDFs are cached outside the vault and reused until the source file changes.

If conversion fails:

1. Install LibreOffice, WPS Office, or Microsoft Office.
2. If using LibreOffice, open plugin settings and set the full path to `soffice.exe` when auto-detection fails.

Common Windows path:

```text
C:\Program Files\LibreOffice\program\soffice.exe
```

## Inline previews (embeds)

Write `![[file.xlsx]]` (also `.xlsm`, `.xls`, `.docx`, `.doc`, `.pptx`, `.ppt`, `.pps`, `.ppsx`) in a note. The file is converted to PDF when the embed scrolls into view and shown inside the note, in reading view and live preview. Use the toolbar to collapse, change pages, zoom, open the file in Obsidian or in its default application, or convert again. `![[file.pptx|300]]` or `![[file.pptx#height=300]]` sets the height; `#page=3` starts at page 3.

## PDF conversion engine

Settings → PDF conversion engine: Auto (Microsoft Office on Windows when installed, otherwise LibreOffice), Microsoft Office (Windows only), or LibreOffice.

## TXT

TXT and LOG files are displayed directly as plain text.

## Copy text

Use `Copy Text` in the toolbar to copy extractable text from:

- `.txt`, `.log`
- `.xlsx`, `.xlsm`
- `.docx`
- `.pptx`, `.ppsx`

Preview content is also selectable with the mouse where the underlying viewer supports selection. Legacy `.ppt`, `.doc`, and `.xls` files are previewed through PDF conversion, so copy behavior depends on the generated PDF text layer.

## OneDrive (Files On-Demand)

Online-only files are downloaded by the operating system when they are opened. While this takes time the view shows "Waiting for the file to become available...". After 120 seconds the preview stops waiting and shows the cause and what to do; it does not retry automatically. Use `Retry` after the file is available.

## GitHub notes

The plugin does not write preview files into your vault. It keeps temporary conversion output in the system temp directory, so your GitHub repository remains clean.
