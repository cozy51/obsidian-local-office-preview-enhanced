# Security Notes

Local Office Preview is designed for local, read-only preview.

## What the plugin does

- Reads supported files from the current Obsidian vault.
- Parses Excel `.xlsx` workbooks locally with a lightweight read-only XML parser for fast preview.
- Extracts Word `.docx` text locally from the document XML for fast preview and copying.
- Runs local LibreOffice `soffice` for PPT, legacy Word, legacy Excel, and optional Excel PDF previews.
- On Windows, can use local WPS Office or Microsoft Office COM automation as a fallback PDF exporter.
- Writes temporary generated PDFs to the operating system temp directory.

## What the plugin does not do

- It does not make network requests.
- It does not upload files.
- It does not write converted PDFs into the vault.
- It does not modify Office documents.

## Remaining risk

Any Obsidian community plugin runs with local plugin permissions. Office conversion also depends on LibreOffice, WPS Office, or Microsoft Office handling the input document. Only preview files from sources you trust.
