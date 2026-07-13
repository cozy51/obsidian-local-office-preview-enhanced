# Obsidian Community Plugin Submission

## Repository

```text
https://github.com/tndgyq/local-office-preview
```

## Plugin ID

```text
local-office-preview
```

## Plugin Name

```text
Local Office Preview
```

## Description

```text
Read-only local preview for PowerPoint, Excel, Word, and text files in Obsidian.
```

## Author

```text
tndgyq
```

## Initial Release

```text
0.2.0
```

## Suggested Directory Summary

Local Office Preview lets you view Office and text files directly in Obsidian without creating duplicate preview files in your vault. It supports fast previews for XLSX and DOCX, local cached PDF previews for PowerPoint and legacy Office formats, and text copying for supported files. It does not upload documents or make network requests.

## Privacy Notes

- No network requests from the plugin.
- No file uploads.
- No edits written back to Office documents.
- Temporary PDF previews are cached in the operating system temp directory, not in the vault.

## Release Assets Required

Attach these files to the GitHub release matching the manifest version:

```text
main.js
manifest.json
styles.css
```
