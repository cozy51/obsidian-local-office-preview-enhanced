# Usage

## Open files

Open a supported file from Obsidian's file explorer:

- `.ppt`, `.pptx`, `.pps`, `.ppsx`
- `.xls`, `.xlsx`
- `.doc`, `.docx`
- `.txt`, `.log`

## Excel

Excel `.xlsx` files open in fast preview mode by default. The plugin reads the workbook locally and renders the selected sheet as a scrollable table.

Use the sheet selector in the toolbar to switch sheets.

Legacy `.xls` files use PDF preview.

Use `PDF Preview` when:

- merged cells or printed page layout matter
- charts need to be visible
- formatting is more important than quick data reading

## PPT and Word

PPT and Word files are converted locally to temporary PDFs, then shown in Obsidian. The plugin tries LibreOffice first. On Windows, it falls back to WPS Office or Microsoft Office.

If conversion fails:

1. Install LibreOffice, WPS Office, or Microsoft Office.
2. If using LibreOffice, open plugin settings and set the full path to `soffice.exe` when auto-detection fails.

Common Windows path:

```text
C:\Program Files\LibreOffice\program\soffice.exe
```

## TXT

TXT and LOG files are displayed directly as plain text.

## GitHub notes

The plugin does not write preview files into your vault. It keeps temporary conversion output in the system temp directory, so your GitHub repository remains clean.
