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
import * as url from "url";

// View type and plugin id differ from the original "Local Office Preview" so both
// plugins can be installed side by side without a view-type collision.
const VIEW_TYPE = "local-office-preview-enhanced-view";
const PLUGIN_ID = "local-office-preview-enhanced";
const PLUGIN_NAME = "Local Office Preview Enhanced";

const PPT_EXTENSIONS = ["ppt", "pptx", "pps", "ppsx"];
const EXCEL_EXTENSIONS = ["xls", "xlsx", "xlsm"];
// Excel formats that share the Office Open XML (ZIP) structure and use the fast table preview.
const FAST_EXCEL_EXTENSIONS = ["xlsx", "xlsm"];
// Formats that may contain VBA macros. PDF export refuses to run unless macros can be disabled.
const MACRO_ENABLED_EXTENSIONS = ["xlsm"];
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

// When reading a file takes longer than this, the view explains that the OS may be
// downloading it (e.g. an online-only OneDrive file).
const FILE_READ_SLOW_MS = 2000;
// Hard limit for reading a source file. The view gives up (no automatic retry) after this.
const FILE_READ_TIMEOUT_MS = 120000;
// Cached PDFs older than this are removed when the plugin loads.
const PDF_CACHE_MAX_AGE_MS = 30 * 24 * 60 * 60 * 1000;
// Temporary conversion files older than this are treated as leftovers of an interrupted run.
const STALE_TEMP_MAX_AGE_MS = 60 * 60 * 1000;

export default class LocalOfficePreviewPlugin extends Plugin {
  settings: LocalOfficePreviewSettings;
  fileReadSlowMs = FILE_READ_SLOW_MS;
  fileReadTimeoutMs = FILE_READ_TIMEOUT_MS;
  private conversions = new Map<string, Promise<string>>();
  private libreOfficeQueue: Promise<unknown> = Promise.resolve();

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
        new Notice(`${PLUGIN_NAME} cache cleared.`);
      }
    });

    // Remove leftovers from interrupted conversions and stale cached PDFs. Runs in the
    // background and never blocks plugin loading.
    window.setTimeout(() => {
      void this.cleanupTempFiles();
    }, 5000);
  }

  async cleanupTempFiles() {
    try {
      const cacheDir = this.getCacheDir();
      const now = Date.now();
      // Work directories and partial PDFs are normally removed right after a conversion;
      // anything older than the stale limit was left behind by a crash. Recent entries may
      // belong to a running conversion and are kept.
      const workDir = path.join(cacheDir, "work");
      const workEntries = await fs.promises.readdir(workDir).catch(() => [] as string[]);
      for (const entry of workEntries) {
        const entryPath = path.join(workDir, entry);
        const stat = await fs.promises.stat(entryPath).catch(() => null);
        if (stat && now - stat.mtimeMs > STALE_TEMP_MAX_AGE_MS) {
          await fs.promises.rm(entryPath, { recursive: true, force: true });
        }
      }
      const entries = await fs.promises.readdir(cacheDir).catch(() => [] as string[]);
      for (const entry of entries) {
        const entryPath = path.join(cacheDir, entry);
        const isTemp = entry.endsWith(".tmp");
        if (!isTemp && !entry.endsWith(".pdf")) continue;
        const stat = await fs.promises.stat(entryPath).catch(() => null);
        if (!stat) continue;
        const maxAge = isTemp ? STALE_TEMP_MAX_AGE_MS : PDF_CACHE_MAX_AGE_MS;
        if (now - stat.mtimeMs > maxAge) {
          await fs.promises.rm(entryPath, { force: true });
        }
      }
    } catch (error) {
      console.warn(`[${PLUGIN_ID}] Temporary file cleanup failed.`, error);
    }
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
      throw new Error(`${PLUGIN_NAME} requires Obsidian desktop with a local filesystem vault.`);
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
    try {
      return fs.existsSync(this.getPdfCachePath(file));
    } catch {
      // The source may be missing or not accessible yet; conversion reports the real cause.
      return false;
    }
  }

  /**
   * Reads a vault file without blocking the UI. Shows a hint through onSlow when the OS
   * takes a while (cloud placeholder being downloaded) and fails with a FileAccessError
   * after a fixed timeout. Never retries automatically.
   */
  readWithTimeout<T>(file: TFile, task: () => Promise<T>, onSlow?: () => void): Promise<T> {
    let fullPath = file.path;
    try {
      fullPath = this.getFullPath(file.path);
    } catch {
      // Keep the vault path for messages.
    }
    return readWithTimeout(task, fullPath, this.fileReadSlowMs, this.fileReadTimeoutMs, onSlow);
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

  async convertOfficeToPdf(file: TFile, force: boolean, onSlow?: () => void): Promise<string> {
    const sourcePath = this.getFullPath(file.path);
    let sourceStat: fs.Stats;
    try {
      sourceStat = await fs.promises.stat(sourcePath);
    } catch (error) {
      throw toFileAccessError(error, sourcePath);
    }
    const cacheKey = crypto
      .createHash("sha1")
      .update(`${sourcePath}:${sourceStat.mtimeMs}:${sourceStat.size}`)
      .digest("hex");
    const pdfPath = path.join(this.getCacheDir(), `${cacheKey}.pdf`);

    if (!force && fs.existsSync(pdfPath)) {
      return pdfPath;
    }

    // The view may ask for the same PDF twice while it opens; share one conversion.
    const running = this.conversions.get(cacheKey);
    if (running) return running;

    const conversion = this.runConversion(file, sourcePath, cacheKey, pdfPath, onSlow);
    this.conversions.set(cacheKey, conversion);
    try {
      return await conversion;
    } finally {
      this.conversions.delete(cacheKey);
    }
  }

  private async runConversion(
    file: TFile,
    sourcePath: string,
    cacheKey: string,
    pdfPath: string,
    onSlow?: () => void
  ): Promise<string> {
    const extension = path.extname(sourcePath).toLowerCase();
    const cacheDir = this.getCacheDir();
    const workDir = path.join(cacheDir, "work", cacheKey);
    const tempPdf = `${pdfPath}.${process.pid}.tmp`;

    await fs.promises.mkdir(workDir, { recursive: true });

    try {
      // Read asynchronously so a cloud placeholder being downloaded cannot freeze Obsidian.
      // Only the temporary copy is handed to the converter; the original file is never opened
      // for writing.
      const data = await this.readWithTimeout(file, () => fs.promises.readFile(sourcePath), onSlow);
      if (data.byteLength === 0) {
        throw new FileAccessError(
          "The file is empty (0 bytes).",
          getFileAccessHint(sourcePath, "empty")
        );
      }
      const tempInput = path.join(workDir, `input${extension}`);
      await fs.promises.writeFile(tempInput, data);

      const errors: string[] = [];

      try {
        await this.convertWithLibreOffice(tempInput, workDir);
        const convertedPdf = path.join(workDir, "input.pdf");
        if (!fs.existsSync(convertedPdf) || fs.statSync(convertedPdf).size === 0) {
          throw new Error("LibreOffice finished without producing a PDF.");
        }
        await fs.promises.copyFile(convertedPdf, tempPdf);
        await fs.promises.rename(tempPdf, pdfPath);
        return pdfPath;
      } catch (error) {
        console.warn(`[${PLUGIN_ID}] LibreOffice conversion failed for ${file.path}.`, error);
        errors.push(`LibreOffice: ${getErrorMessage(error)}`);
      }

      if (process.platform === "win32") {
        try {
          await this.convertWithDesktopOffice(tempInput, tempPdf);
          if (!fs.existsSync(tempPdf)) {
            throw new Error("Desktop Office finished without producing a PDF.");
          }
          await fs.promises.rename(tempPdf, pdfPath);
          return pdfPath;
        } catch (error) {
          console.warn(`[${PLUGIN_ID}] Desktop Office/WPS conversion failed for ${file.path}.`, error);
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
    } finally {
      // Temporary input copies and converter output are always removed; only the final
      // cached PDF is kept (outside the vault).
      await fs.promises.rm(workDir, { recursive: true, force: true }).catch((error) => {
        console.warn(`[${PLUGIN_ID}] Could not remove temporary directory ${workDir}.`, error);
      });
      await fs.promises.rm(tempPdf, { force: true }).catch(() => undefined);
    }
  }

  getLibreOfficeProfileDir(): string {
    return path.join(os.tmpdir(), PLUGIN_ID, "libreoffice-profile");
  }

  /**
   * Prepares a dedicated LibreOffice user profile with macros disabled, VBA loading disabled,
   * no link updates and no formula recalculation on load. Using a separate profile also keeps
   * conversions independent from a LibreOffice window the user may have open.
   */
  async prepareLibreOfficeProfile(): Promise<string> {
    const profileDir = this.getLibreOfficeProfileDir();
    const userDir = path.join(profileDir, "user");
    await fs.promises.mkdir(userDir, { recursive: true });
    await fs.promises.writeFile(
      path.join(userDir, "registrymodifications.xcu"),
      LIBREOFFICE_SAFE_REGISTRY,
      "utf8"
    );
    return profileDir;
  }

  async convertWithLibreOffice(inputPath: string, outputDir: string): Promise<void> {
    // LibreOffice cannot run two conversions with the same profile at once; serialize them.
    const run = async () => {
      const profileDir = await this.prepareLibreOfficeProfile();
      await execFilePromise(this.findSoffice(), [
        `-env:UserInstallation=${url.pathToFileURL(profileDir).href}`,
        "--headless",
        "--invisible",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        "--nolockcheck",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        outputDir,
        inputPath
      ]);
    };
    const queued = this.libreOfficeQueue.then(run, run);
    this.libreOfficeQueue = queued.catch(() => undefined);
    await queued;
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
  renderToken = 0;
  // In-flight binary read for the current file, shared by overlapping renders.
  binaryLoad: { path: string; promise: Promise<ArrayBuffer> } | null = null;

  constructor(leaf: WorkspaceLeaf, plugin: LocalOfficePreviewPlugin) {
    super(leaf);
    this.plugin = plugin;
  }

  getViewType() {
    return VIEW_TYPE;
  }

  getDisplayText() {
    return this.file ? this.file.basename : PLUGIN_NAME;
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
    this.binaryLoad = null;
    await this.renderFilePreview(file, { forcePdf: false });
  }

  async onUnloadFile(file: TFile) {
    await super.onUnloadFile(file);
    this.pdfRenderToken += 1;
    this.renderToken += 1;
    this.revokePdfObjectUrl();
    this.file = null;
    this.workbook = null;
    this.binaryLoad = null;
    this.selectedSheet = "";
    this.contentEl.empty();
    this.contentEl.removeClass("lop-view");
  }

  async onClose() {
    await super.onClose();
    this.pdfRenderToken += 1;
    this.renderToken += 1;
    this.revokePdfObjectUrl();
    this.contentEl.empty();
    this.contentEl.removeClass("lop-view");
  }

  async renderFilePreview(file: TFile, options: { forcePdf: boolean }) {
    this.pdfRenderToken += 1;
    this.renderToken += 1;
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
      await this.renderText(file, body, status, this.renderToken);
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

  async renderText(file: TFile, body: HTMLElement, status: HTMLElement, token: number) {
    body.empty();
    try {
      const text = await this.plugin.readWithTimeout(
        file,
        () => this.app.vault.read(file),
        () => this.showWaitingForFile(file, body, status, token)
      );
      if (token !== this.renderToken) return;
      body.empty();
      body.createEl("pre", { cls: "lop-text", text });
      status.setText(`Text preview: ${file.path}`);
    } catch (error) {
      if (token !== this.renderToken) return;
      body.empty();
      this.renderError(body, status, error, file);
    }
  }

  /** Reads the current file's bytes once, even if several renders overlap. */
  readFileBinary(file: TFile, onSlow?: () => void): Promise<ArrayBuffer> {
    if (this.binaryLoad && this.binaryLoad.path === file.path) {
      return this.binaryLoad.promise;
    }
    const promise = this.plugin.readWithTimeout(file, () => this.app.vault.readBinary(file), onSlow);
    const load = { path: file.path, promise };
    this.binaryLoad = load;
    promise.catch(() => {
      // Allow a manual retry to read the file again.
      if (this.binaryLoad === load) this.binaryLoad = null;
    });
    return promise;
  }

  showWaitingForFile(file: TFile, body: HTMLElement, status: HTMLElement, token: number) {
    if (token !== this.renderToken) return;
    body.empty();
    const seconds = Math.round(this.plugin.fileReadTimeoutMs / 1000);
    const waiting = body.createDiv({ cls: "lop-empty" });
    waiting.createDiv({ text: "Waiting for the file to become available..." });
    waiting.createDiv({
      text: isCloudSyncedPath(this.getFullPathSafe(file))
        ? `This file looks like it is in OneDrive or another cloud folder. If it is online-only, the OS is downloading it now. The preview gives up after ${seconds} seconds.`
        : `Reading the file is taking longer than usual. The preview gives up after ${seconds} seconds.`
    });
    status.setText(`Waiting for file: ${file.path}`);
  }

  getFullPathSafe(file: TFile): string {
    try {
      return this.plugin.getFullPath(file.path);
    } catch {
      return file.path;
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
      return this.plugin.readWithTimeout(file, () => this.app.vault.read(file));
    }

    if (FAST_EXCEL_EXTENSIONS.includes(extension)) {
      const workbook = this.workbook || parseXlsxFast(new Uint8Array(await this.readFileBinary(file)));
      const sheetName = this.selectedSheet || workbook.sheets[0]?.name || "";
      return workbookToText(workbook, sheetName);
    }

    if (extension === "docx") {
      return extractDocxText(new Uint8Array(await this.readFileBinary(file)));
    }

    if (extension === "pptx" || extension === "ppsx") {
      return extractPptxText(new Uint8Array(await this.readFileBinary(file)));
    }

    throw new Error("Copy Text currently supports TXT, LOG, XLSX, XLSM, DOCX, PPTX, and PPSX. Legacy DOC/XLS/PPT can still be copied from the PDF viewer when text selection is available.");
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

    if (!FAST_EXCEL_EXTENSIONS.includes(extension)) {
      this.schedulePdfRender(file, body, status, false);
      return;
    }

    body.empty();
    body.createDiv({ cls: "lop-empty", text: "Loading workbook..." });
    status.setText(`Excel fast preview: ${file.path}`);
    const token = this.renderToken;

    try {
      if (!this.workbook) {
        const buffer = await this.readFileBinary(
          file,
          () => this.showWaitingForFile(file, body, status, token)
        );
        if (token !== this.renderToken) return;
        if (!this.workbook) {
          this.workbook = parseXlsxFast(new Uint8Array(buffer));
          this.selectedSheet = this.workbook.sheets[0]?.name || "";
        }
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
      if (token !== this.renderToken) return;
      body.empty();
      this.renderError(body, status, error, file);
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
    // Only the rows that can be displayed are parsed (large sheets stay responsive).
    const preview = getSheetPreview(this.workbook, sheet, maxRows);
    const rowCount = preview.rowCount;
    const columnCount = Math.min(maxColumns, preview.columnCount);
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
      const row = preview.rows[rowIndex - 1] || [];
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
    const token = this.renderToken;

    try {
      const buffer = await this.readFileBinary(file, () => this.showWaitingForFile(file, body, status, token));
      if (token !== this.renderToken) return;
      const text = extractDocxText(new Uint8Array(buffer));
      body.empty();
      body.createEl("pre", {
        cls: "lop-text lop-docx-text",
        text: text || "(No extractable text found.)"
      });
      status.setText(`DOCX text preview: ${file.path}`);
    } catch (error) {
      if (token !== this.renderToken) return;
      body.empty();
      this.renderError(body, status, error, file);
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
    const token = this.pdfRenderToken;
    body.empty();
    const hasCache = !force && this.plugin.hasPdfCache(file);
    body.createDiv({
      cls: "lop-empty",
      text: hasCache ? "Loading cached PDF preview..." : "Converting locally to PDF..."
    });
    status.setText(hasCache ? `Loading cached PDF: ${file.path}` : `Converting: ${file.path}`);

    try {
      const pdfPath = await this.plugin.convertOfficeToPdf(file, force, () => {
        if (token !== this.pdfRenderToken) return;
        body.empty();
        const seconds = Math.round(this.plugin.fileReadTimeoutMs / 1000);
        body.createDiv({
          cls: "lop-empty",
          text: `Waiting for the file to become available... If it is online-only in OneDrive, the OS is downloading it now. The preview gives up after ${seconds} seconds.`
        });
        status.setText(`Waiting for file: ${file.path}`);
      });
      if (token !== this.pdfRenderToken) return;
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
      if (token !== this.pdfRenderToken) return;
      body.empty();
      this.renderError(body, status, error, file);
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

  renderError(body: HTMLElement, status: HTMLElement, error: unknown, file?: TFile) {
    const message = error instanceof Error ? error.message : String(error);
    console.error(`[${PLUGIN_ID}] Preview failed${file ? ` for ${file.path}` : ""}.`, error);
    status.setText("Preview failed");
    const container = body.createDiv({ cls: "lop-error" });
    container.createDiv({ text: "Preview failed." });
    container.createEl("p", { text: message });
    if (error instanceof FileAccessError || error instanceof WorkbookFormatError) {
      container.createEl("p", { text: error.hint });
    } else {
      container.createEl("p", {
        text: "For PPT, Word, legacy .xls, and Excel PDF preview, install LibreOffice, set the full soffice.exe path in plugin settings, or use WPS/Microsoft Office on Windows."
      });
      container.createEl("code", {
        text: "C:\\Program Files\\LibreOffice\\program\\soffice.exe"
      });
    }
    if (file) {
      // Manual retry only; the plugin never retries on its own.
      const retryButton = container.createEl("button", { text: "Retry" });
      retryButton.addEventListener("click", () => {
        this.workbook = null;
        this.binaryLoad = null;
        void this.renderFilePreview(file, { forcePdf: false });
      });
    }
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
    $candidate = $null
    try {
      $candidate = New-Object -ComObject $progId
    } catch {
      $errors += "$($progId): $($_.Exception.Message)"
      continue
    }
    # 3 = msoAutomationSecurityForceDisable: never run VBA macros in opened files.
    $macrosDisabled = $false
    try { $candidate.AutomationSecurity = 3; $macrosDisabled = ($candidate.AutomationSecurity -eq 3) } catch {}
    if (-not $macrosDisabled -and $requireMacroDisable) {
      $errors += "$($progId): macros could not be disabled, skipped"
      try { $candidate.Quit() | Out-Null } catch {}
      [System.Runtime.InteropServices.Marshal]::ReleaseComObject($candidate) | Out-Null
      continue
    }
    return $candidate
  }
  throw "No supported Office/WPS COM application could be created. $($errors -join '; ')"
}
`;
  const requireMacroDisable = MACRO_ENABLED_EXTENSIONS.includes(extension.replace(".", "")) ? "$true" : "$false";

  if (PPT_EXTENSIONS.includes(extension.replace(".", ""))) {
    return `
$ErrorActionPreference = 'Stop'
$requireMacroDisable = ${requireMacroDisable}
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
$requireMacroDisable = ${requireMacroDisable}
${createComHelper}
$inputPath = ${input}
$outputPath = ${output}
$app = $null
$workbook = $null
try {
  $app = New-FirstComObject @('Ket.Application', 'Excel.Application')
  $app.DisplayAlerts = $false
  try { $app.EnableEvents = $false } catch {}
  try { $app.AskToUpdateLinks = $false } catch {}
  # UpdateLinks = 0: do not update external links; ReadOnly = true.
  $workbook = $app.Workbooks.Open($inputPath, 0, $true)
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
$requireMacroDisable = ${requireMacroDisable}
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

/** A source file could not be read (missing, locked, cloud download failed, timeout...). */
class FileAccessError extends Error {
  hint: string;
  code: string;

  constructor(message: string, hint: string, code = "") {
    super(message);
    this.name = "FileAccessError";
    this.hint = hint;
    this.code = code;
  }
}

/** The file was read but is not a usable Office Open XML workbook. */
class WorkbookFormatError extends Error {
  hint: string;

  constructor(message: string, hint: string) {
    super(message);
    this.name = "WorkbookFormatError";
    this.hint = hint;
  }
}

function readWithTimeout<T>(
  task: () => Promise<T>,
  fullPath: string,
  slowMs: number,
  timeoutMs: number,
  onSlow?: () => void
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    let settled = false;
    const startedAt = Date.now();
    const slowTimer = window.setTimeout(() => {
      if (settled) return;
      console.info(`[${PLUGIN_ID}] Reading ${fullPath} is taking longer than ${slowMs} ms (cloud download?).`);
      try {
        onSlow?.();
      } catch (error) {
        console.warn(`[${PLUGIN_ID}] Could not show the waiting message.`, error);
      }
    }, slowMs);
    const timeoutTimer = window.setTimeout(() => {
      if (settled) return;
      settled = true;
      window.clearTimeout(slowTimer);
      // The pending OS read cannot be cancelled, but the view is released and no retry is made.
      const seconds = Math.round(timeoutMs / 1000);
      const error = new FileAccessError(
        `Reading the file did not finish within ${seconds} seconds.`,
        getFileAccessHint(fullPath, "timeout"),
        "TIMEOUT"
      );
      console.warn(`[${PLUGIN_ID}] Timed out reading ${fullPath}.`);
      reject(error);
    }, timeoutMs);

    const finish = () => {
      settled = true;
      window.clearTimeout(slowTimer);
      window.clearTimeout(timeoutTimer);
    };

    let promise: Promise<T>;
    try {
      promise = task();
    } catch (error) {
      promise = Promise.reject(error);
    }
    promise.then(
      (value) => {
        if (settled) return;
        finish();
        const elapsed = Date.now() - startedAt;
        if (elapsed >= slowMs) console.info(`[${PLUGIN_ID}] Read ${fullPath} in ${elapsed} ms.`);
        resolve(value);
      },
      (error) => {
        if (settled) return;
        finish();
        const accessError = toFileAccessError(error, fullPath);
        console.warn(`[${PLUGIN_ID}] Could not read ${fullPath}.`, error);
        reject(accessError);
      }
    );
  });
}

type FileAccessProblem = "timeout" | "missing" | "denied" | "busy" | "cloud" | "empty" | "other";

function toFileAccessError(error: unknown, fullPath: string): Error {
  if (error instanceof FileAccessError) return error;
  const code = isRecord(error) && typeof error.code === "string" ? error.code : "";
  const message = getErrorMessage(error);
  let problem: FileAccessProblem;
  let summary: string;

  switch (code) {
    case "ENOENT":
    case "ENOTDIR":
      problem = "missing";
      summary = "The file was not found on disk.";
      break;
    case "EACCES":
    case "EPERM":
      problem = "denied";
      summary = "Access to the file was denied.";
      break;
    case "EBUSY":
    case "ETXTBSY":
      problem = "busy";
      summary = "The file is locked by another program.";
      break;
    case "ETIMEDOUT":
    case "EIO":
    case "UNKNOWN":
    case "ECANCELED":
    case "EDEADLK":
    case "ENOTCONN":
    case "ENETDOWN":
    case "ENETUNREACH":
    case "EHOSTUNREACH":
    case "ECONNRESET":
    case "EAGAIN":
      problem = "cloud";
      summary = "The operating system could not provide the file contents.";
      break;
    default:
      if (/cloud|provider|offline|network/i.test(message)) {
        problem = "cloud";
        summary = "The operating system could not provide the file contents.";
      } else if (code) {
        problem = "other";
        summary = "The file could not be read.";
      } else {
        // Not a file-system error (e.g. a bug); keep it unchanged.
        return error instanceof Error ? error : new Error(message);
      }
  }

  return new FileAccessError(`${summary} (${code || "error"}: ${message})`, getFileAccessHint(fullPath, problem), code);
}

function getFileAccessHint(fullPath: string, problem: FileAccessProblem): string {
  const cloud = isCloudSyncedPath(fullPath);
  const keepOnDevice = process.platform === "darwin"
    ? "In Finder, right-click the file and choose \"Keep Downloaded\" (or \"Always Keep on This Device\")"
    : "In File Explorer, right-click the file and choose \"Always keep on this device\"";
  const cloudSteps = `Make sure OneDrive is running, signed in and online, and that syncing is not paused. ${keepOnDevice}, wait until the download finishes, then press Retry.`;

  switch (problem) {
    case "timeout":
      return cloud
        ? `The file may still be downloading from OneDrive, or OneDrive may be offline or paused. ${cloudSteps}`
        : "The disk or network drive did not respond in time. Check that the drive is available, then press Retry.";
    case "missing":
      return cloud
        ? "The file may have been moved, renamed or deleted by OneDrive synchronization. Check the file in File Explorer/Finder and wait for OneDrive to finish syncing."
        : "The file may have been moved, renamed or deleted outside Obsidian.";
    case "denied":
      return cloud
        ? `OneDrive or the operating system blocked access to the file. ${cloudSteps}`
        : "Check the file permissions, and that no security software is blocking Obsidian.";
    case "busy":
      return "Close the file in Excel or other programs (or wait for OneDrive to finish syncing it), then press Retry.";
    case "cloud":
      return cloud
        ? `The online-only file could not be downloaded. ${cloudSteps}`
        : "The disk, network drive or cloud provider reported an I/O error. Check that the storage is available, then press Retry.";
    case "empty":
      return cloud
        ? "The file has no content yet. It may not be synchronized by OneDrive. Wait for synchronization to finish, then press Retry."
        : "The file has no content.";
    default:
      return cloud ? cloudSteps : "Check that the file can be opened in its native application, then press Retry.";
  }
}

/** Best-effort detection of OneDrive (and similar cloud) folders for clearer messages. */
function isCloudSyncedPath(fullPath: string): boolean {
  const normalized = fullPath.replace(/\\/g, "/").toLowerCase();
  const roots = [process.env.OneDrive, process.env.OneDriveCommercial, process.env.OneDriveConsumer]
    .filter((value): value is string => typeof value === "string" && value.length > 0)
    .map((value) => value.replace(/\\/g, "/").toLowerCase().replace(/\/+$/, ""));
  if (roots.some((root) => normalized === root || normalized.startsWith(`${root}/`))) return true;
  return /\/onedrive( - [^/]*)?\//.test(normalized)
    || /\/library\/cloudstorage\//.test(normalized);
}

const LIBREOFFICE_SAFE_REGISTRY = `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Filter/Import/VBA"><prop oor:name="Load" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Filter/Import/VBA"><prop oor:name="Executable" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Filter/Import/VBA"><prop oor:name="Load" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Filter/Import/VBA"><prop oor:name="Executable" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Impress/Filter/Import/VBA"><prop oor:name="Load" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="FirstRun" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="ShowTipOfTheDay" oor:op="fuse"><value>false</value></prop></item>
</oor:items>
`;

function unique<T>(items: T[]): T[] {
  return [...new Set(items)];
}

interface FastWorkbook {
  sheets: FastSheet[];
  zip: Record<string, Uint8Array>;
  sharedStrings: string[];
}

interface FastSheet {
  name: string;
  partPath: string;
  // All rows; parsed on demand (Copy Text) or when the sheet fits within the row limit.
  rows: string[][] | null;
  preview: SheetPreview | null;
}

interface SheetPreview {
  rows: string[][];
  rowCount: number;
  columnCount: number;
  rowLimit: number;
}

interface WorkbookSheetRef {
  name: string;
  relationshipId: string;
}

function parseXlsxFast(bytes: Uint8Array): FastWorkbook {
  // .xlsx and .xlsm share the same Office Open XML package layout. Only XML parts are
  // extracted: VBA projects (xl/vbaProject.bin), images and embedded objects are never
  // decompressed, let alone executed.
  const zip = unzipOfficePackage(bytes, (name) => /\.(xml|rels)$/i.test(name));
  const workbookPath = findWorkbookPath(zip);
  const workbookXml = readZipText(zip, workbookPath);
  const workbookRelsXml = readZipText(zip, getRelationshipsPath(workbookPath));
  const sharedStrings = readSharedStrings(zip);
  const sheetRefs = readWorkbookSheets(workbookXml);
  const relationships = readWorkbookRelationships(workbookRelsXml);

  // Worksheets are parsed lazily, when a sheet is first displayed.
  const sheets = sheetRefs.map((sheetRef): FastSheet => {
    const target = relationships.get(sheetRef.relationshipId);
    const normalizedTarget = target ? normalizeSheetTarget(target, workbookPath) : "";
    const exists = Boolean(normalizedTarget && zip[normalizedTarget]);
    return {
      name: sheetRef.name,
      partPath: exists ? normalizedTarget : "",
      rows: exists ? null : [],
      preview: null
    };
  });

  return { sheets, zip, sharedStrings };
}

function getSheetRows(workbook: FastWorkbook, sheet: FastSheet): string[][] {
  if (!sheet.rows) {
    sheet.rows = readWorksheetRows(readZipText(workbook.zip, sheet.partPath), workbook.sharedStrings);
  }
  return sheet.rows;
}

function getSheetPreview(workbook: FastWorkbook, sheet: FastSheet, rowLimit: number): SheetPreview {
  if (sheet.rows) {
    return { rows: sheet.rows, rowCount: sheet.rows.length, columnCount: getMaxColumnCount(sheet.rows), rowLimit };
  }
  if (sheet.preview && sheet.preview.rowLimit >= rowLimit) return sheet.preview;

  const xml = readZipText(workbook.zip, sheet.partPath);
  const limited = readWorksheetRowsLimited(xml, workbook.sharedStrings, rowLimit);
  if (!limited) {
    // Unusual markup: fall back to parsing the whole sheet, exactly like before.
    const rows = getSheetRows(workbook, sheet);
    return { rows, rowCount: rows.length, columnCount: getMaxColumnCount(rows), rowLimit };
  }
  if (limited.complete) {
    sheet.rows = limited.rows;
    return { rows: limited.rows, rowCount: limited.rows.length, columnCount: getMaxColumnCount(limited.rows), rowLimit };
  }
  sheet.preview = { rows: limited.rows, rowCount: limited.rowCount, columnCount: limited.columnCount, rowLimit };
  return sheet.preview;
}

/**
 * Parses only the first rows of a worksheet (up to rowLimit) with the regular XML parser,
 * and derives the total row count and the used column count from the rest of the markup
 * without building a DOM for it. Returns null when the markup is not in the usual form so
 * the caller can fall back to a full parse.
 */
function readWorksheetRowsLimited(
  xml: string,
  sharedStrings: string[],
  rowLimit: number
): { rows: string[][]; rowCount: number; columnCount: number; complete: boolean } | null {
  const rootStart = xml.indexOf("<worksheet");
  const dataStart = xml.indexOf("<sheetData");
  if (rootStart < 0 || dataStart < 0) return null;
  const rootTag = xml.slice(rootStart, xml.indexOf(">", rootStart) + 1);
  const dataOpenEnd = xml.indexOf(">", dataStart);
  if (!rootTag || dataOpenEnd < 0) return null;
  if (xml[dataOpenEnd - 1] === "/") return { rows: [], rowCount: 0, columnCount: 0, complete: true };
  const dataEnd = xml.indexOf("</sheetData>", dataOpenEnd);
  if (dataEnd < 0) return null;

  let cursor = dataOpenEnd + 1;
  let cutAt = cursor;
  let complete = true;
  for (;;) {
    const rowStart = findRowTag(xml, cursor, dataEnd);
    if (rowStart < 0) break;
    const tagEnd = xml.indexOf(">", rowStart);
    if (tagEnd < 0 || tagEnd > dataEnd) return null;
    const rowNumberMatch = /\sr="(\d+)"/.exec(xml.slice(rowStart, tagEnd));
    if (!rowNumberMatch) return null;
    if (Number.parseInt(rowNumberMatch[1], 10) > rowLimit) {
      complete = false;
      break;
    }
    const rowEnd = xml[tagEnd - 1] === "/" ? tagEnd + 1 : xml.indexOf("</row>", tagEnd) + "</row>".length;
    if (rowEnd < tagEnd || rowEnd > dataEnd) return null;
    cutAt = rowEnd;
    cursor = rowEnd;
  }

  const rootClose = rootTag.endsWith("/>") ? null : "</worksheet>";
  if (!rootClose) return null;
  const partial = `${rootTag}<sheetData>${xml.slice(dataOpenEnd + 1, cutAt)}</sheetData>${rootClose}`;
  const rows = readWorksheetRows(partial, sharedStrings);
  if (complete) return { rows, rowCount: rows.length, columnCount: getMaxColumnCount(rows), complete };

  // Total rows: number of the last row element (rows are stored in ascending order).
  const lastRowStart = xml.lastIndexOf("<row", dataEnd);
  const lastRowMatch = lastRowStart >= cutAt
    ? /\sr="(\d+)"/.exec(xml.slice(lastRowStart, xml.indexOf(">", lastRowStart)))
    : null;
  if (!lastRowMatch) return null;
  const rowCount = Math.max(rows.length, Number.parseInt(lastRowMatch[1], 10));

  // Used columns over the whole sheet, from cell references.
  let columnCount = getMaxColumnCount(rows);
  const cellRef = /<c\b[^>]*?\sr="([A-Za-z]{1,3})\d+"/g;
  cellRef.lastIndex = cutAt;
  let match: RegExpExecArray | null;
  while ((match = cellRef.exec(xml)) !== null && match.index < dataEnd) {
    const columnIndex = cellRefToColumnIndex(match[1]) + 1;
    if (columnIndex > columnCount) columnCount = columnIndex;
  }
  return { rows, rowCount, columnCount, complete };
}

/** Finds the next "<row" start tag (not e.g. "<rowBreaks") between from and end. */
function findRowTag(xml: string, from: number, end: number): number {
  let index = xml.indexOf("<row", from);
  while (index >= 0 && index < end) {
    const next = xml.charAt(index + 4);
    if (next === " " || next === ">" || next === "/" || next === "\t" || next === "\n" || next === "\r") return index;
    index = xml.indexOf("<row", index + 4);
  }
  return -1;
}

function readSharedStrings(zip: Record<string, Uint8Array>): string[] {
  const entry = zip["xl/sharedStrings.xml"];
  if (!entry) return [];
  const doc = parseXml(strFromU8(entry));
  return Array.from(doc.getElementsByTagName("si")).map((item) => readStringItemText(item));
}

/**
 * Returns the visible text of a shared/inline string item. Phonetic guides (<rPh>, used by
 * Japanese Excel for furigana) are skipped so "東京" is not shown as "東京トウキョウ".
 */
function readStringItemText(item: Element): string {
  let text = "";
  for (const node of Array.from(item.getElementsByTagName("t"))) {
    let ancestor = node.parentNode;
    let isPhonetic = false;
    while (ancestor && ancestor !== item) {
      if (ancestor.nodeName === "rPh") {
        isPhonetic = true;
        break;
      }
      ancestor = ancestor.parentNode;
    }
    if (!isPhonetic) text += node.textContent || "";
  }
  return text;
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
  for (const row of getSheetRows(workbook, sheet)) {
    // Empty rows are holes in the sparse row array.
    lines.push(Array.from(row || [], (value) => cleanCellForCopy(value || "")).join("\t"));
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
    return inlineString ? readStringItemText(inlineString) : "";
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
  if (!entry) {
    throw new WorkbookFormatError(
      `Missing XLSX entry: ${key}`,
      "The file is not a complete Excel workbook. It may be corrupted, partially synced, or saved in a different format."
    );
  }
  return strFromU8(entry);
}

function parseXml(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new WorkbookFormatError(
      "The file contains malformed XML.",
      "The file may be corrupted or incompletely synced. Open it in Excel to repair it, or wait until synchronization finishes and press Retry."
    );
  }
  return doc;
}

/** Unzips an Office Open XML package and turns low-level ZIP errors into a readable message. */
function unzipOfficePackage(bytes: Uint8Array, include: (name: string) => boolean): Record<string, Uint8Array> {
  if (bytes.byteLength === 0) {
    throw new WorkbookFormatError(
      "The file is empty (0 bytes).",
      "If the file is stored in OneDrive, it may not be synchronized yet. Wait for synchronization to finish, or re-save the file in Excel, then press Retry."
    );
  }
  // Encrypted (password-protected) Office files and legacy .xls are OLE compound files.
  if (bytes.byteLength >= 4 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    throw new WorkbookFormatError(
      "The file is not an Office Open XML (ZIP) workbook. It is probably password-protected (encrypted) or a legacy .xls file with a different extension.",
      "Fast preview cannot read encrypted workbooks. Remove the password in Excel, or use PDF Preview if the file is a renamed legacy workbook."
    );
  }
  try {
    return unzipSync(bytes, { filter: (entry) => include(entry.name) });
  } catch (error) {
    throw new WorkbookFormatError(
      `The file could not be read as an Excel workbook (${getErrorMessage(error)}).`,
      "The file may be corrupted or incompletely downloaded. Check that it opens in Excel; if it is stored in OneDrive, wait for synchronization to finish and press Retry."
    );
  }
}

function findWorkbookPath(zip: Record<string, Uint8Array>): string {
  if (zip["xl/workbook.xml"]) return "xl/workbook.xml";
  // Fall back to the package relationship that points at the main workbook part.
  const rootRels = zip["_rels/.rels"];
  if (rootRels) {
    const doc = parseXml(strFromU8(rootRels));
    for (const relationship of Array.from(doc.getElementsByTagName("Relationship"))) {
      const type = relationship.getAttribute("Type") || "";
      const target = relationship.getAttribute("Target") || "";
      if (/\/officeDocument$/.test(type) && target) {
        return target.replace(/\\/g, "/").replace(/^\/+/, "");
      }
    }
  }
  return "xl/workbook.xml";
}

function getRelationshipsPath(partPath: string): string {
  const slash = partPath.lastIndexOf("/");
  const dir = slash >= 0 ? partPath.slice(0, slash + 1) : "";
  const name = slash >= 0 ? partPath.slice(slash + 1) : partPath;
  return `${dir}_rels/${name}.rels`;
}

function normalizeSheetTarget(target: string, workbookPath = "xl/workbook.xml"): string {
  const raw = target.replace(/\\/g, "/");
  if (raw.startsWith("/")) return raw.replace(/^\/+/, "");
  const normalized = raw.replace(/^\.\//, "");
  if (normalized.startsWith("xl/")) return normalized;
  const slash = workbookPath.lastIndexOf("/");
  const baseDir = slash >= 0 ? workbookPath.slice(0, slash + 1) : "";
  const parts = `${baseDir}${normalized}`.split("/");
  const resolved: string[] = [];
  for (const part of parts) {
    if (part === "..") resolved.pop();
    else if (part && part !== ".") resolved.push(part);
  }
  return resolved.join("/");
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
