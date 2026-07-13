# Changelog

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
