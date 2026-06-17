# Security Notes

Local Office Preview is designed for local, read-only preview.

## What the plugin does

- Reads supported files from the current Obsidian vault.
- Parses Excel workbooks locally with the bundled `xlsx` library for fast preview.
- Runs local LibreOffice `soffice` for PPT, Word, and optional Excel PDF previews.
- Writes temporary generated PDFs to the operating system temp directory.

## What the plugin does not do

- It does not make network requests.
- It does not upload files.
- It does not write converted PDFs into the vault.
- It does not modify Office documents.

## Remaining risk

Any Obsidian community plugin runs with local plugin permissions. Office conversion also depends on LibreOffice's handling of the input document. Only preview files from sources you trust.
