# Third-Party Notices

Local Office Preview Enhanced is derived from Local Office Preview by tndgyq (MIT License, see `LICENSE`) and uses the following third-party packages:

## Runtime Dependencies

- `fflate`
  - License: MIT
  - Purpose: Local ZIP/XML parsing for XLSX, XLSM, DOCX, and PPTX text extraction.

## Development Dependencies

- `obsidian`
  - License: MIT
  - Purpose: Obsidian plugin API typings.

- `esbuild`
  - License: MIT
  - Purpose: Plugin bundling.

- `typescript`
  - License: Apache-2.0
  - Purpose: TypeScript compilation.

- `jsdom`
  - License: MIT
  - Purpose: DOM implementation for the automated tests (not bundled into `main.js`).

## Test Fixtures

- `test/fixtures/vbaProject.bin`
  - Source: XlsxWriter examples (https://github.com/jmcnamara/XlsxWriter), Copyright John McNamara
  - License: BSD-2-Clause
  - Purpose: Sample VBA project used to build macro-enabled test workbooks. Not shipped in the plugin.

For exact dependency versions, see `package-lock.json`.
