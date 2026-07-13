import {
  App,
  FileView,
  Notice,
  Plugin,
  PluginSettingTab,
  Setting,
  TFile,
  WorkspaceLeaf
} from "obsidian";
import { strFromU8, unzipSync } from "fflate";
import * as childProcess from "child_process";
import * as crypto from "crypto";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";

const VIEW_TYPE = "local-office-preview-view";
const PLUGIN_ID = "local-office-preview";

const PPT_EXTENSIONS = ["ppt", "pptx", "pps", "ppsx"];
const EXCEL_EXTENSIONS = ["xls", "xlsx"];
const WORD_EXTENSIONS = ["doc", "docx"];
const FAST_WORD_EXTENSIONS = ["docx"];
const TEXT_EXTENSIONS = ["txt", "log"];
const ALL_EXTENSIONS = [
  ...PPT_EXTENSIONS,
  ...EXCEL_EXTENSIONS,
  ...WORD_EXTENSIONS,
  ...TEXT_EXTENSIONS
];

interface LocalOfficePreviewSettings {
  sofficePath: string;
  autoConvertOffice: boolean;
  maxExcelRows: number;
  maxExcelColumns: number;
}

const DEFAULT_SETTINGS: LocalOfficePreviewSettings = {
  sofficePath: "",
  autoConvertOffice: true,
  maxExcelRows: 300,
  maxExcelColumns: 80
};

export default class LocalOfficePreviewPlugin extends Plugin {
  settings: LocalOfficePreviewSettings;

  async onload() {
    this.settings = normalizeSettings(await this.loadData());

    this.registerView(VIEW_TYPE, (leaf) => new LocalOfficePreviewView(leaf, this));
    this.registerFileExtensions();
    this.addSettingTab(new LocalOfficePreviewSettingTab(this.app, this));

    this.addCommand({
      id: "refresh-current-preview",
      name: "Refresh current preview",
      checkCallback: (checking) => {
        const view = this.app.workspace.getActiveViewOfType(LocalOfficePreviewView);
        if (!view || !view.file) return false;
        if (checking) return true;
        void view.renderFilePreview(view.file, { forcePdf: true });
        return true;
      }
    });

    this.addCommand({
      id: "clear-temp-cache",
      name: "Clear temporary PDF cache",
      callback: () => {
        const cacheDir = this.getCacheDir();
        if (fs.existsSync(cacheDir)) {
          fs.rmSync(cacheDir, { recursive: true, force: true });
        }
        new Notice("Local Office Preview cache cleared.");
      }
    });
  }

  async saveSettings() {
    await this.saveData(this.settings);
  }

  registerFileExtensions() {
    for (const extension of ALL_EXTENSIONS) {
      try {
        this.registerExtensions([extension], VIEW_TYPE);
      } catch (error) {
        console.warn(
          `[${PLUGIN_ID}] Could not register .${extension}. It may already be handled by another plugin.`,
          error
        );
      }
    }
  }

  getVaultBasePath(): string {
    const adapter = this.app.vault.adapter as {
      getBasePath?: () => string;
    };
    if (!adapter || typeof adapter.getBasePath !== "function") {
      throw new Error("Local Office Preview requires Obsidian desktop with a local filesystem vault.");
    }
    return adapter.getBasePath();
  }

  getFullPath(vaultPath: string): string {
    const adapter = this.app.vault.adapter as {
      getFullPath?: (path: string) => string;
    };
    if (adapter && typeof adapter.getFullPath === "function") {
      return adapter.getFullPath(vaultPath);
    }
    return path.join(this.getVaultBasePath(), vaultPath);
  }

  getCacheDir(): string {
    const vaultKey = crypto.createHash("sha1").update(this.getVaultBasePath()).digest("hex");
    return path.join(os.tmpdir(), PLUGIN_ID, vaultKey);
  }

  getPdfCachePath(file: TFile): string {
    const sourcePath = this.getFullPath(file.path);
    const sourceStat = fs.statSync(sourcePath);
    const cacheKey = crypto
      .createHash("sha1")
      .update(`${sourcePath}:${sourceStat.mtimeMs}:${sourceStat.size}`)
      .digest("hex");
    return path.join(this.getCacheDir(), `${cacheKey}.pdf`);
  }

  hasPdfCache(file: TFile): boolean {
    return fs.existsSync(this.getPdfCachePath(file));
  }

  findSoffice(): string {
    const configured = this.settings.sofficePath ? [this.settings.sofficePath] : [];
    const candidates = [
      ...configured,
      "soffice",
      "libreoffice",
      "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
      "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
      "/Applications/LibreOffice.app/Contents/MacOS/soffice",
      "/usr/bin/soffice",
      "/usr/local/bin/soffice",
      "/snap/bin/libreoffice"
    ];

    for (const candidate of unique(candidates.filter(Boolean))) {
      if (candidate === "soffice" || candidate === "libreoffice") return candidate;
      if (fs.existsSync(candidate)) return candidate;
    }
    return this.settings.sofficePath || "soffice";
  }

  async convertOfficeToPdf(file: TFile, force: boolean): Promise<string> {
    const sourcePath = this.getFullPath(file.path);
    const sourceStat = fs.statSync(sourcePath);
    const extension = path.extname(sourcePath);
    const cacheKey = crypto
      .createHash("sha1")
      .update(`${sourcePath}:${sourceStat.mtimeMs}:${sourceStat.size}`)
      .digest("hex");

    const cacheDir = this.getCacheDir();
    const workDir = path.join(cacheDir, "work", cacheKey);
    const pdfPath = this.getPdfCachePath(file);

    if (!force && fs.existsSync(pdfPath)) {
      return pdfPath;
    }

    fs.mkdirSync(workDir, { recursive: true });
    fs.mkdirSync(cacheDir, { recursive: true });

    const tempInput = path.join(workDir, `input${extension}`);
    fs.copyFileSync(sourcePath, tempInput);

    const errors: string[] = [];

    try {
      await this.convertWithLibreOffice(tempInput, workDir);
      const convertedPdf = path.join(workDir, "input.pdf");
      if (!fs.existsSync(convertedPdf)) {
        throw new Error("LibreOffice finished without producing a PDF.");
      }
      fs.copyFileSync(convertedPdf, pdfPath);
      return pdfPath;
    } catch (error) {
      errors.push(`LibreOffice: ${getErrorMessage(error)}`);
    }

    if (process.platform === "win32") {
      try {
        await this.convertWithDesktopOffice(tempInput, pdfPath);
        if (!fs.existsSync(pdfPath)) {
          throw new Error("Desktop Office finished without producing a PDF.");
        }
        return pdfPath;
      } catch (error) {
        errors.push(`Desktop Office/WPS: ${getErrorMessage(error)}`);
      }
    }

    throw new Error(
      [
        "Could not create a PDF preview.",
        "Install LibreOffice, set the soffice.exe path in plugin settings, or use WPS/Microsoft Office on Windows.",
        ...errors
      ].join("\n")
    );
  }

  async convertWithLibreOffice(inputPath: string, outputDir: string): Promise<void> {
    await execFilePromise(this.findSoffice(), [
      "--headless",
      "--nologo",
      "--nodefault",
      "--nofirststartwizard",
      "--convert-to",
      "pdf",
      "--outdir",
      outputDir,
      inputPath
    ]);
  }

  async convertWithDesktopOffice(inputPath: string, outputPath: string): Promise<void> {
    const extension = path.extname(inputPath).toLowerCase();
    const script = getDesktopOfficeExportScript(inputPath, outputPath, extension);
    await execFilePromise("powershell.exe", [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-Command",
      script
    ]);
  }
}

class LocalOfficePreviewView extends FileView {
  plugin: LocalOfficePreviewPlugin;
  file: TFile | null = null;
  workbook: FastWorkbook | null = null;
  selectedSheet = "";
  pdfObjectUrl: string | null = null;
  pdfRenderToken = 0;

  constructor(leaf: WorkspaceLeaf, plugin: LocalOfficePreviewPlugin) {
    super(leaf);
    this.plugin = plugin;
  }

  getViewType() {
    return VIEW_TYPE;
  }

  getDisplayText() {
    return this.file ? this.file.basename : "Local Office Preview";
  }

  async onOpen() {
    await super.onOpen();
    window.setTimeout(() => {
      if (!this.file) return;
      const extension = this.file.extension.toLowerCase();
      if (!PPT_EXTENSIONS.includes(extension) && !extension.includes("xls") && extension !== "doc") return;
      void this.renderFilePreview(this.file, { forcePdf: false });
    }, 150);
  }

  async onLoadFile(file: TFile) {
    await super.onLoadFile(file);
    this.file = file;
    this.workbook = null;
    this.selectedSheet = "";
    await this.renderFilePreview(file, { forcePdf: false });
  }

  async onUnloadFile(file: TFile) {
    await super.onUnloadFile(file);
    this.pdfRenderToken += 1;
    this.revokePdfObjectUrl();
    this.file = null;
    this.workbook = null;
    this.selectedSheet = "";
    this.contentEl.empty();
    this.contentEl.removeClass("lop-view");
  }

  async onClose() {
    await super.onClose();
    this.pdfRenderToken += 1;
    this.revokePdfObjectUrl();
    this.contentEl.empty();
    this.contentEl.removeClass("lop-view");
  }

  async renderFilePreview(file: TFile, options: { forcePdf: boolean }) {
    this.pdfRenderToken += 1;
    this.revokePdfObjectUrl();
    this.file = file;
    this.contentEl.empty();
    this.contentEl.removeClass("lop-view");

    const root = this.contentEl.createDiv({ cls: "lop-view" });
    const toolbar = root.createDiv({ cls: "lop-toolbar" });
    const body = root.createDiv({ cls: "lop-body" });
    const status = toolbar.createDiv({ cls: "lop-status", text: file.path });
    const copyButton = toolbar.createEl("button", { text: "Copy Text" });
    copyButton.addEventListener("click", () => {
      void this.copyFileText(file, copyButton, status);
    });
    const extension = file.extension.toLowerCase();

    if (TEXT_EXTENSIONS.includes(extension)) {
      await this.renderText(file, body, status);
      return;
    }

    if (EXCEL_EXTENSIONS.includes(extension)) {
      await this.renderExcel(file, toolbar, body, status, extension);
      return;
    }

    if (FAST_WORD_EXTENSIONS.includes(extension)) {
      await this.renderDocx(file, body, status);
      return;
    }

    if (PPT_EXTENSIONS.includes(extension) || WORD_EXTENSIONS.includes(extension)) {
      const refreshButton = toolbar.createEl("button", { text: "Refresh PDF" });
      refreshButton.addEventListener("click", () => {
        void this.renderPdf(file, body, status, true);
      });

      this.schedulePdfRender(file, body, status, options.forcePdf);
      return;
    }

    body.createDiv({ cls: "lop-error", text: `Unsupported file type: ${extension}` });
  }

  async renderText(file: TFile, body: HTMLElement, status: HTMLElement) {
    body.empty();
    try {
      const text = await this.app.vault.read(file);
      body.createEl("pre", { cls: "lop-text", text });
      status.setText(`Text preview: ${file.path}`);
    } catch (error) {
      this.renderError(body, status, error);
    }
  }

  async copyFileText(file: TFile, button: HTMLButtonElement, status: HTMLElement) {
    const originalText = button.textContent || "Copy Text";
    button.textContent = "Copying...";
    button.disabled = true;

    try {
      const text = await this.extractCopyText(file);
      if (!text.trim()) {
        new Notice("No copyable text found.");
        return;
      }
      await navigator.clipboard.writeText(text);
      new Notice("Copied preview text.");
      status.setText(`Copied text: ${file.path}`);
    } catch (error) {
      const message = getErrorMessage(error);
      new Notice(message);
      status.setText(`Copy failed: ${message}`);
    } finally {
      button.textContent = originalText;
      button.disabled = false;
    }
  }

  async extractCopyText(file: TFile): Promise<string> {
    const extension = file.extension.toLowerCase();

    if (TEXT_EXTENSIONS.includes(extension)) {
      return this.app.vault.read(file);
    }

    if (extension === "xlsx") {
      const workbook = this.workbook || parseXlsxFast(new Uint8Array(await this.app.vault.readBinary(file)));
      const sheetName = this.selectedSheet || workbook.sheets[0]?.name || "";
      return workbookToText(workbook, sheetName);
    }

    if (extension === "docx") {
      return extractDocxText(new Uint8Array(await this.app.vault.readBinary(file)));
    }

    if (extension === "pptx" || extension === "ppsx") {
      return extractPptxText(new Uint8Array(await this.app.vault.readBinary(file)));
    }

    throw new Error("Copy Text currently supports TXT, LOG, XLSX, DOCX, PPTX, and PPSX. Legacy DOC/XLS/PPT can still be copied from the PDF viewer when text selection is available.");
  }

  async renderExcel(
    file: TFile,
    toolbar: HTMLElement,
    body: HTMLElement,
    status: HTMLElement,
    extension: string
  ) {
    const pdfButton = toolbar.createEl("button", { text: "PDF Preview" });
    pdfButton.addEventListener("click", () => {
      void this.renderPdf(file, body, status, false);
    });

    if (extension === "xls") {
      this.schedulePdfRender(file, body, status, false);
      return;
    }

    body.empty();
    body.createDiv({ cls: "lop-empty", text: "Loading workbook..." });
    status.setText(`Excel fast preview: ${file.path}`);

    try {
      if (!this.workbook) {
        const buffer = await this.app.vault.readBinary(file);
        this.workbook = parseXlsxFast(new Uint8Array(buffer));
        this.selectedSheet = this.workbook.sheets[0]?.name || "";
      }

      const sheetSelect = toolbar.createEl("select");
      for (const sheetName of this.workbook.sheets.map((sheet) => sheet.name)) {
        sheetSelect.createEl("option", {
          text: sheetName,
          value: sheetName
        });
      }
      sheetSelect.value = this.selectedSheet;
      sheetSelect.addEventListener("change", () => {
        this.selectedSheet = sheetSelect.value;
        this.renderExcelSheet(body, status);
      });

      this.renderExcelSheet(body, status);
    } catch (error) {
      this.renderError(body, status, error);
    }
  }

  renderExcelSheet(body: HTMLElement, status: HTMLElement) {
    body.empty();
    if (!this.workbook || !this.selectedSheet) {
      body.createDiv({ cls: "lop-empty", text: "This workbook has no visible sheets." });
      return;
    }

    const sheet = this.workbook.sheets.find((candidate) => candidate.name === this.selectedSheet);
    if (!sheet) {
      body.createDiv({ cls: "lop-empty", text: "Selected sheet could not be found." });
      return;
    }

    const maxRows = Math.max(1, this.plugin.settings.maxExcelRows);
    const maxColumns = Math.max(1, this.plugin.settings.maxExcelColumns);
    const rowCount = sheet.rows.length;
    const columnCount = Math.min(maxColumns, getMaxColumnCount(sheet.rows));
    const visibleRowCount = Math.min(maxRows, rowCount);

    body.createDiv({
      cls: "lop-sheet-info",
      text: `${this.selectedSheet} · showing ${visibleRowCount}/${rowCount} rows · ${columnCount} columns`
    });

    const tableWrap = body.createDiv({ cls: "lop-table-wrap" });
    const table = tableWrap.createEl("table", { cls: "lop-table" });
    const thead = table.createEl("thead");
    const headerRow = thead.createEl("tr");
    headerRow.createEl("th", { text: "#" });
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      headerRow.createEl("th", { text: columnLabel(columnIndex) });
    }

    const tbody = table.createEl("tbody");
    for (let rowIndex = 1; rowIndex <= visibleRowCount; rowIndex += 1) {
      const row = sheet.rows[rowIndex - 1] || [];
      const tr = tbody.createEl("tr");
      tr.createEl("th", { text: String(rowIndex) });
      for (let columnIndex = 1; columnIndex <= columnCount; columnIndex += 1) {
        tr.createEl("td", { text: row[columnIndex - 1] || "" });
      }
    }

    status.setText(`Excel fast preview: ${this.file?.path ?? ""}`);
  }

  async renderDocx(file: TFile, body: HTMLElement, status: HTMLElement) {
    body.empty();
    body.createDiv({ cls: "lop-empty", text: "Loading DOCX preview..." });
    status.setText(`DOCX text preview: ${file.path}`);

    try {
      const text = extractDocxText(new Uint8Array(await this.app.vault.readBinary(file)));
      body.empty();
      body.createEl("pre", {
        cls: "lop-text lop-docx-text",
        text: text || "(No extractable text found.)"
      });
      status.setText(`DOCX text preview: ${file.path}`);
    } catch (error) {
      body.empty();
      this.renderError(body, status, error);
    }
  }

  schedulePdfRender(file: TFile, body: HTMLElement, status: HTMLElement, force: boolean) {
    const token = ++this.pdfRenderToken;
    const filePath = file.path;
    body.empty();
    const hasCache = !force && this.plugin.hasPdfCache(file);
    body.createDiv({
      cls: "lop-empty",
      text: hasCache ? "Loading cached PDF preview..." : "Converting locally to PDF..."
    });
    status.setText(hasCache ? `Loading cached PDF: ${file.path}` : `Converting: ${file.path}`);

    const run = () => {
      if (this.pdfRenderToken !== token) return;
      if (!this.file || this.file.path !== filePath) return;
      void this.renderPdf(file, body, status, force);
    };

    window.setTimeout(run, 100);
  }

  async renderPdf(file: TFile, body: HTMLElement, status: HTMLElement, force: boolean) {
    body.empty();
    const hasCache = !force && this.plugin.hasPdfCache(file);
    body.createDiv({
      cls: "lop-empty",
      text: hasCache ? "Loading cached PDF preview..." : "Converting locally to PDF..."
    });
    status.setText(hasCache ? `Loading cached PDF: ${file.path}` : `Converting: ${file.path}`);

    try {
      const pdfPath = await this.plugin.convertOfficeToPdf(file, force);
      const pdfUrl = this.createPdfObjectUrl(pdfPath);
      body.empty();
      const iframe = body.createEl("iframe", {
        cls: "lop-pdf",
        attr: {
          src: pdfUrl
        }
      });
      iframe.setAttr("title", `${file.basename}.pdf`);
      status.setText(`PDF preview: ${path.basename(pdfPath)}`);
    } catch (error) {
      body.empty();
      this.renderError(body, status, error);
    }
  }

  createPdfObjectUrl(pdfPath: string): string {
    this.revokePdfObjectUrl();
    const bytes = fs.readFileSync(pdfPath);
    const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    const blob = new Blob([arrayBuffer], { type: "application/pdf" });
    this.pdfObjectUrl = URL.createObjectURL(blob);
    return this.pdfObjectUrl;
  }

  revokePdfObjectUrl() {
    if (this.pdfObjectUrl) {
      URL.revokeObjectURL(this.pdfObjectUrl);
      this.pdfObjectUrl = null;
    }
  }

  renderError(body: HTMLElement, status: HTMLElement, error: unknown) {
    const message = error instanceof Error ? error.message : String(error);
    status.setText("Preview failed");
    const container = body.createDiv({ cls: "lop-error" });
    container.createDiv({ text: "Preview failed." });
    container.createEl("p", { text: message });
    container.createEl("p", {
      text: "For PPT, Word, legacy .xls, and Excel PDF preview, install LibreOffice, set the full soffice.exe path in plugin settings, or use WPS/Microsoft Office on Windows."
    });
    container.createEl("code", {
      text: "C:\\Program Files\\LibreOffice\\program\\soffice.exe"
    });
  }
}

class LocalOfficePreviewSettingTab extends PluginSettingTab {
  plugin: LocalOfficePreviewPlugin;

  constructor(app: App, plugin: LocalOfficePreviewPlugin) {
    super(app, plugin);
    this.plugin = plugin;
  }

  display() {
    const { containerEl } = this;
    containerEl.empty();

    new Setting(containerEl).setName("Local Office Preview").setHeading();

    new Setting(containerEl)
      .setName("LibreOffice soffice path")
      .setDesc("Leave empty to auto-detect. Set the full path if PDF conversion fails.")
      .addText((text) =>
        text
          .setPlaceholder("C:\\Program Files\\LibreOffice\\program\\soffice.exe")
          .setValue(this.plugin.settings.sofficePath)
          .onChange(async (value) => {
            this.plugin.settings.sofficePath = value.trim();
            await this.plugin.saveSettings();
          })
      );

    new Setting(containerEl)
      .setName("Excel fast preview row limit")
      .setDesc("Limits rows rendered in Obsidian for performance.")
      .addText((text) =>
        text
          .setPlaceholder("300")
          .setValue(String(this.plugin.settings.maxExcelRows))
          .onChange(async (value) => {
            this.plugin.settings.maxExcelRows = parsePositiveInteger(value, DEFAULT_SETTINGS.maxExcelRows);
            await this.plugin.saveSettings();
          })
      );

    new Setting(containerEl)
      .setName("Excel fast preview column limit")
      .setDesc("Limits columns rendered in Obsidian for performance.")
      .addText((text) =>
        text
          .setPlaceholder("80")
          .setValue(String(this.plugin.settings.maxExcelColumns))
          .onChange(async (value) => {
            this.plugin.settings.maxExcelColumns = parsePositiveInteger(value, DEFAULT_SETTINGS.maxExcelColumns);
            await this.plugin.saveSettings();
          })
      );

    containerEl.createEl("p", {
      text: "The plugin is read-only, does not make network requests, and stores PDF previews in the system temp directory instead of your vault."
    });
  }
}

function execFilePromise(command: string, args: string[]): Promise<void> {
  return new Promise((resolve, reject) => {
    childProcess.execFile(
      command,
      args,
      { windowsHide: true, timeout: 120000 },
      (error, stdout, stderr) => {
        if (error) {
          const detail = [error.message, stdout, stderr].filter(Boolean).join("\n");
          reject(new Error(detail));
          return;
        }
        resolve();
      }
    );
  });
}

function getDesktopOfficeExportScript(inputPath: string, outputPath: string, extension: string): string {
  const input = toPowerShellString(inputPath);
  const output = toPowerShellString(outputPath);
  const createComHelper = `
function New-FirstComObject([string[]]$progIds) {
  $errors = @()
  foreach ($progId in $progIds) {
    try {
      return New-Object -ComObject $progId
    } catch {
      $errors += "$($progId): $($_.Exception.Message)"
    }
  }
  throw "No supported Office/WPS COM application could be created. $($errors -join '; ')"
}
`;

  if (PPT_EXTENSIONS.includes(extension.replace(".", ""))) {
    return `
$ErrorActionPreference = 'Stop'
${createComHelper}
$inputPath = ${input}
$outputPath = ${output}
$app = $null
$presentation = $null
try {
  $app = New-FirstComObject @('Kwpp.Application', 'PowerPoint.Application')
  $presentation = $app.Presentations.Open($inputPath, $true, $true, $false)
  $presentation.SaveAs($outputPath, 32)
} finally {
  if ($presentation -ne $null) { $presentation.Close() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) | Out-Null }
  if ($app -ne $null) { $app.Quit() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }
}
`;
  }

  if (EXCEL_EXTENSIONS.includes(extension.replace(".", ""))) {
    return `
$ErrorActionPreference = 'Stop'
${createComHelper}
$inputPath = ${input}
$outputPath = ${output}
$app = $null
$workbook = $null
try {
  $app = New-FirstComObject @('Ket.Application', 'Excel.Application')
  $app.DisplayAlerts = $false
  $workbook = $app.Workbooks.Open($inputPath, 3, $true)
  $workbook.ExportAsFixedFormat(0, $outputPath)
} finally {
  if ($workbook -ne $null) { $workbook.Close($false) | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null }
  if ($app -ne $null) { $app.Quit() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }
}
`;
  }

  if (WORD_EXTENSIONS.includes(extension.replace(".", ""))) {
    return `
$ErrorActionPreference = 'Stop'
${createComHelper}
$inputPath = ${input}
$outputPath = ${output}
$app = $null
$document = $null
try {
  $app = New-FirstComObject @('Kwps.Application', 'Word.Application')
  $app.Visible = $false
  $document = $app.Documents.Open($inputPath, $false, $true)
  $document.ExportAsFixedFormat($outputPath, 17)
} finally {
  if ($document -ne $null) { $document.Close($false) | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($document) | Out-Null }
  if ($app -ne $null) { $app.Quit() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }
}
`;
  }

  throw new Error(`Desktop Office PDF export does not support ${extension}.`);
}

function toPowerShellString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

function getErrorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function unique<T>(items: T[]): T[] {
  return [...new Set(items)];
}

interface FastWorkbook {
  sheets: FastSheet[];
}

interface FastSheet {
  name: string;
  rows: string[][];
}

interface WorkbookSheetRef {
  name: string;
  relationshipId: string;
}

function parseXlsxFast(bytes: Uint8Array): FastWorkbook {
  const zip = unzipSync(bytes);
  const workbookXml = readZipText(zip, "xl/workbook.xml");
  const workbookRelsXml = readZipText(zip, "xl/_rels/workbook.xml.rels");
  const sharedStrings = readSharedStrings(zip);
  const sheetRefs = readWorkbookSheets(workbookXml);
  const relationships = readWorkbookRelationships(workbookRelsXml);

  const sheets = sheetRefs.map((sheetRef) => {
    const target = relationships.get(sheetRef.relationshipId);
    const normalizedTarget = target ? normalizeSheetTarget(target) : "";
    const rows = normalizedTarget && zip[normalizedTarget]
      ? readWorksheetRows(readZipText(zip, normalizedTarget), sharedStrings)
      : [];
    return {
      name: sheetRef.name,
      rows
    };
  });

  return { sheets };
}

function readSharedStrings(zip: Record<string, Uint8Array>): string[] {
  const entry = zip["xl/sharedStrings.xml"];
  if (!entry) return [];
  const doc = parseXml(strFromU8(entry));
  return Array.from(doc.getElementsByTagName("si")).map((item) => item.textContent || "");
}

function readWorkbookSheets(xml: string): WorkbookSheetRef[] {
  const doc = parseXml(xml);
  return Array.from(doc.getElementsByTagName("sheet")).map((sheet) => ({
    name: sheet.getAttribute("name") || "Sheet",
    relationshipId: sheet.getAttribute("r:id") || ""
  }));
}

function readWorkbookRelationships(xml: string): Map<string, string> {
  const doc = parseXml(xml);
  const relationships = new Map<string, string>();
  for (const relationship of Array.from(doc.getElementsByTagName("Relationship"))) {
    const id = relationship.getAttribute("Id");
    const target = relationship.getAttribute("Target");
    if (id && target) relationships.set(id, target);
  }
  return relationships;
}

function readWorksheetRows(xml: string, sharedStrings: string[]): string[][] {
  const doc = parseXml(xml);
  const rows: string[][] = [];

  for (const rowEl of Array.from(doc.getElementsByTagName("row"))) {
    const rowNumber = Number.parseInt(rowEl.getAttribute("r") || "", 10);
    const rowIndex = Number.isFinite(rowNumber) ? rowNumber - 1 : rows.length;
    const row: string[] = rows[rowIndex] || [];

    for (const cellEl of Array.from(rowEl.getElementsByTagName("c"))) {
      const ref = cellEl.getAttribute("r") || "";
      const columnIndex = cellRefToColumnIndex(ref);
      if (columnIndex < 0) continue;
      row[columnIndex] = readCellValue(cellEl, sharedStrings);
    }

    rows[rowIndex] = row;
  }

  return rows;
}

function workbookToText(workbook: FastWorkbook, selectedSheet: string): string {
  const sheet = workbook.sheets.find((candidate) => candidate.name === selectedSheet) || workbook.sheets[0];
  if (!sheet) return "";

  const lines = [`[${sheet.name}]`];
  for (const row of sheet.rows) {
    lines.push(row.map(cleanCellForCopy).join("\t"));
  }
  return lines.join("\n");
}

function extractDocxText(bytes: Uint8Array): string {
  const zip = unzipSync(bytes);
  const docEntries = Object.keys(zip)
    .filter((key) =>
      key === "word/document.xml"
      || /^word\/header\d+\.xml$/.test(key)
      || /^word\/footer\d+\.xml$/.test(key)
    )
    .sort((a, b) => {
      if (a === "word/document.xml") return -1;
      if (b === "word/document.xml") return 1;
      return a.localeCompare(b);
    });

  const sections: string[] = [];
  for (const entry of docEntries) {
    sections.push(extractParagraphText(readZipText(zip, entry), "w:p", "w:t"));
  }
  return sections.filter(Boolean).join("\n\n");
}

function extractPptxText(bytes: Uint8Array): string {
  const zip = unzipSync(bytes);
  const slideEntries = Object.keys(zip)
    .filter((key) => /^ppt\/slides\/slide\d+\.xml$/.test(key))
    .sort((a, b) => getSlideNumber(a) - getSlideNumber(b));

  const slides: string[] = [];
  for (const entry of slideEntries) {
    const slideText = extractParagraphText(readZipText(zip, entry), "a:p", "a:t");
    if (slideText.trim()) {
      slides.push(`Slide ${getSlideNumber(entry)}\n${slideText}`);
    }
  }
  return slides.join("\n\n");
}

function extractParagraphText(xml: string, paragraphTag: string, textTag: string): string {
  const doc = parseXml(xml);
  const paragraphs = Array.from(doc.getElementsByTagName(paragraphTag));
  const lines: string[] = [];

  for (const paragraph of paragraphs) {
    const text = Array.from(paragraph.getElementsByTagName(textTag))
      .map((node) => node.textContent || "")
      .join("");
    if (text.trim()) lines.push(text);
  }

  return lines.join("\n");
}

function getSlideNumber(pathValue: string): number {
  const match = pathValue.match(/slide(\d+)\.xml$/);
  return match ? Number.parseInt(match[1], 10) : 0;
}

function cleanCellForCopy(value: string): string {
  return value.replace(/\r?\n/g, " ").replace(/\t/g, " ").trim();
}

function readCellValue(cellEl: Element, sharedStrings: string[]): string {
  const type = cellEl.getAttribute("t");
  if (type === "inlineStr") {
    const inlineString = cellEl.getElementsByTagName("is")[0];
    return inlineString?.textContent || "";
  }

  const value = cellEl.getElementsByTagName("v")[0]?.textContent || "";
  if (type === "s") {
    const sharedStringIndex = Number.parseInt(value, 10);
    return sharedStrings[sharedStringIndex] || "";
  }

  if (type === "b") return value === "1" ? "TRUE" : "FALSE";
  return value;
}

function readZipText(zip: Record<string, Uint8Array>, key: string): string {
  const entry = zip[key];
  if (!entry) throw new Error(`Missing XLSX entry: ${key}`);
  return strFromU8(entry);
}

function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, "application/xml");
}

function normalizeSheetTarget(target: string): string {
  const normalized = target.replace(/\\/g, "/").replace(/^\/+/, "");
  if (normalized.startsWith("xl/")) return normalized;
  return `xl/${normalized}`;
}

function cellRefToColumnIndex(ref: string): number {
  const letters = (ref.match(/^[A-Z]+/i) || [""])[0].toUpperCase();
  if (!letters) return -1;
  let index = 0;
  for (const letter of letters) {
    index = index * 26 + (letter.charCodeAt(0) - 64);
  }
  return index - 1;
}

function getMaxColumnCount(rows: string[][]): number {
  return rows.reduce((max, row) => Math.max(max, row.length), 0);
}

function columnLabel(index: number): string {
  let label = "";
  let current = index + 1;
  while (current > 0) {
    const remainder = (current - 1) % 26;
    label = String.fromCharCode(65 + remainder) + label;
    current = Math.floor((current - 1) / 26);
  }
  return label;
}

function normalizeSettings(value: unknown): LocalOfficePreviewSettings {
  const source = isRecord(value) ? value : {};
  return {
    sofficePath: typeof source.sofficePath === "string" ? source.sofficePath : DEFAULT_SETTINGS.sofficePath,
    autoConvertOffice: typeof source.autoConvertOffice === "boolean"
      ? source.autoConvertOffice
      : DEFAULT_SETTINGS.autoConvertOffice,
    maxExcelRows: parsePositiveIntegerValue(source.maxExcelRows, DEFAULT_SETTINGS.maxExcelRows),
    maxExcelColumns: parsePositiveIntegerValue(source.maxExcelColumns, DEFAULT_SETTINGS.maxExcelColumns)
  };
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function parsePositiveIntegerValue(value: unknown, fallback: number): number {
  if (typeof value === "number" && Number.isFinite(value) && value >= 1) {
    return Math.floor(value);
  }
  if (typeof value === "string") {
    return parsePositiveInteger(value, fallback);
  }
  return fallback;
}

function parsePositiveInteger(value: string, fallback: number): number {
  const parsed = Number.parseInt(value, 10);
  if (!Number.isFinite(parsed) || parsed < 1) return fallback;
  return parsed;
}
