// Automated integration tests for Local Office Preview Enhanced.
//
// The real plugin source (main.ts) is bundled with a stubbed "obsidian" module and run in
// Node.js with a jsdom DOM. File reading, XLSX/XLSM parsing, PDF conversion through the
// locally installed LibreOffice, error handling and the plugin lifecycle are exercised
// for real. Obsidian's UI itself, Windows/macOS and real OneDrive are NOT covered here.
//
// Usage: npm test   (requires Python 3 + XlsxWriter + python-pptx and LibreOffice)
import { execFileSync } from "node:child_process";
import * as crypto from "node:crypto";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import esbuild from "esbuild";
import { JSDOM } from "jsdom";
import { strToU8, zipSync } from "fflate";
import { runOfficeEmbedTests } from "./office-embed-tests.mjs";

const require = createRequire(import.meta.url);
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "..");
const work = fs.mkdtempSync(path.join(os.tmpdir(), "lope-test-"));
const vault = path.join(work, "vault");
const VIEW_TYPE = "local-office-preview-enhanced-view";
const PLUGIN_ID = "local-office-preview-enhanced";
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

// ---------------------------------------------------------------------------
// Environment
// ---------------------------------------------------------------------------
console.log(`Work directory: ${work}`);
execFileSync("python3", [path.join(here, "fixtures", "generate_fixtures.py"), vault], { stdio: "inherit" });

// A real URL so window.localStorage works (Obsidian keeps its display language there).
const dom = new JSDOM("<!doctype html><html><body></body></html>", { url: "https://obsidian.test/" });
globalThis.window = dom.window;
globalThis.document = dom.window.document;
globalThis.DOMParser = dom.window.DOMParser;
globalThis.HTMLElement = dom.window.HTMLElement;
globalThis.MutationObserver = dom.window.MutationObserver;
// Stands in for Electron's shell in tests (records what would be opened).
const shellCalls = [];
globalThis.__lopeElectronShell = { openPath: async (target) => { shellCalls.push(target); return ""; } };
const clipboard = { text: "" };
Object.defineProperty(globalThis.navigator, "clipboard", {
  value: { writeText: async (text) => { clipboard.text = text; } },
  configurable: true
});

const bundlePath = path.join(work, "plugin.test.cjs");
await esbuild.build({
  entryPoints: [path.join(here, "entry.js")],
  bundle: true,
  platform: "node",
  format: "cjs",
  target: "es2018",
  outfile: bundlePath,
  alias: { obsidian: path.join(here, "obsidian-stub.js") },
  logLevel: "warning"
});
const LOPE = require(bundlePath);
const { LocalOfficePreviewPlugin, obsidian } = LOPE;
obsidian.installDomHelpers(dom.window);

// Capture plugin logs so tests can assert that causes are logged.
const logs = [];
for (const level of ["info", "warn", "error"]) {
  const original = console[level].bind(console);
  console[level] = (...args) => {
    logs.push({ level, text: args.map((a) => (a instanceof Error ? a.message : String(a))).join(" ") });
    if (process.env.LOPE_VERBOSE) original(...args);
  };
}

// ---------------------------------------------------------------------------
// Tiny test runner
// ---------------------------------------------------------------------------
const results = [];
async function test(name, fn, { skip = false } = {}) {
  if (process.env.LOPE_ONLY && !name.includes(process.env.LOPE_ONLY)) return;
  if (skip) {
    results.push({ name, status: "SKIP" });
    process.stdout.write(`SKIP  ${name}\n`);
    return;
  }
  const started = Date.now();
  try {
    await fn();
    results.push({ name, status: "PASS", ms: Date.now() - started });
    process.stdout.write(`PASS  ${name} (${Date.now() - started} ms)\n`);
  } catch (error) {
    results.push({ name, status: "FAIL", error });
    process.stdout.write(`FAIL  ${name}\n      ${error && error.stack ? error.stack.split("\n").slice(0, 4).join("\n      ") : error}\n`);
  }
}

function assert(condition, message) {
  if (!condition) throw new Error(`Assertion failed: ${message}`);
}

async function waitFor(predicate, timeoutMs = 10000, label = "condition") {
  const started = Date.now();
  for (;;) {
    const value = predicate();
    if (value) return value;
    if (Date.now() - started > timeoutMs) throw new Error(`Timed out waiting for ${label}`);
    await new Promise((resolve) => setTimeout(resolve, 20));
  }
}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function hashTree(dir) {
  const hash = crypto.createHash("sha256");
  const walk = (current) => {
    for (const entry of fs.readdirSync(current, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
      const full = path.join(current, entry.name);
      if (entry.isDirectory()) walk(full);
      else {
        const stat = fs.statSync(full);
        hash.update(`${path.relative(dir, full)}:${stat.size}:${stat.mtimeMs}:`);
        hash.update(fs.readFileSync(full));
      }
    }
  };
  walk(dir);
  return hash.digest("hex");
}

// ---------------------------------------------------------------------------
// Helpers to drive the plugin like Obsidian does
// ---------------------------------------------------------------------------
async function loadPlugin(app, data = null) {
  const plugin = new LocalOfficePreviewPlugin(app, { id: PLUGIN_ID, version: "1.0.0" });
  plugin._data = data;
  await plugin.onload();
  return plugin;
}

async function openFile(app, vaultPath) {
  const file = new obsidian.TFile(vaultPath);
  const type = app.viewRegistry.getTypeByExtension(file.extension);
  assert(type === VIEW_TYPE, `.${file.extension} should open in ${VIEW_TYPE}, got ${type}`);
  const leaf = new obsidian.WorkspaceLeaf(app);
  const view = app.viewRegistry.viewByType[type](leaf);
  app.openLeaves.push(leaf);
  document.body.appendChild(view.containerEl);
  await view.onOpen();
  // Obsidian does not await onLoadFile before showing the view; neither do we.
  const loading = view.onLoadFile(file);
  return { view, file, loading, el: view.contentEl };
}

async function closeView(view) {
  if (view.file) await view.onUnloadFile(view.file);
  await view.onClose();
  view.containerEl.remove();
  for (const appLeaves of [view.app.openLeaves]) {
    const index = appLeaves.indexOf(view.leaf);
    if (index >= 0) appLeaves.splice(index, 1);
  }
}

const text = (el, selector) => Array.from(el.querySelectorAll(selector)).map((node) => node.textContent);
const cell = (el, rowNumber, columnLetter) => {
  const columnIndex = columnLetter.charCodeAt(0) - 64; // column A = td index 1 (th is index 0)
  const row = el.querySelectorAll("table.lop-table tbody tr")[rowNumber - 1];
  return row ? row.children[columnIndex]?.textContent : undefined;
};
const button = (el, label) => Array.from(el.querySelectorAll("button")).find((b) => b.textContent === label);

async function expectWorkbook(el, label) {
  await waitFor(() => el.querySelector("table.lop-table") || el.querySelector(".lop-error"), 20000, `${label} table`);
  // The view re-renders once ~150 ms after opening (original behaviour); interact afterwards
  // like a user would, so buttons are not stale.
  await sleep(250);
  await waitFor(() => el.querySelector("table.lop-table") || el.querySelector(".lop-error"), 20000, `${label} table`);
  const error = el.querySelector(".lop-error");
  assert(!error, `${label}: unexpected error: ${error && error.textContent}`);
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------
const vaultHashBefore = hashTree(vault);
const app = new obsidian.App(vault);
const plugin = await loadPlugin(app);

await test("拡張子登録: xlsm を含む全形式が登録される", async () => {
  const expected = ["ppt", "pptx", "pps", "ppsx", "xls", "xlsx", "xlsm", "doc", "docx", "txt", "log"];
  for (const ext of expected) {
    assert(app.viewRegistry.getTypeByExtension(ext) === VIEW_TYPE, `.${ext} registered`);
    // Obsidian shows registered extensions in the file explorer (isSupportedFile).
    assert(app.viewRegistry.isExtensionRegistered(ext), `.${ext} visible in explorer`);
  }
});

await test("拡張子の大文字小文字: UPPER CASE.XLSM が xlsm として扱われる", async () => {
  const { view, el, loading } = await openFile(app, "UPPER CASE.XLSM");
  await loading;
  await expectWorkbook(el, "UPPER CASE.XLSM");
  assert(cell(el, 1, "A") === "Header 1", "A1");
  await closeView(view);
});

await test("通常の.xlsm: 値・真偽値・数式キャッシュ値・結合セル(左上値)を表示", async () => {
  const { view, el, loading } = await openFile(app, "basic.xlsm");
  await loading;
  await expectWorkbook(el, "basic.xlsm");
  assert(cell(el, 1, "A") === "Header 1", `A1=${cell(el, 1, "A")}`);
  assert(cell(el, 1, "B") === "日本語の見出し", "B1 Japanese");
  assert(cell(el, 2, "A") === "123", "A2 number");
  assert(cell(el, 2, "B") === "4.5", "B2 decimal");
  assert(cell(el, 2, "C") === "TRUE", "C2 boolean");
  assert(cell(el, 2, "D") === "246", "D2 cached formula value");
  assert(cell(el, 4, "A") === "Merged 1", "merged range top-left value");
  assert(cell(el, 10, "F") === "far cell", "F10");
  assert(text(el, ".lop-status")[0].includes("Excel fast preview"), "status");
  assert(button(el, "PDF Preview") && button(el, "Copy Text"), "toolbar buttons same as .xlsx");
  await closeView(view);
});

await test("VBAマクロを含む.xlsm: プレビュー可能で vbaProject.bin を展開しない", async () => {
  const { view, el, loading } = await openFile(app, "macro.xlsm");
  await loading;
  await expectWorkbook(el, "macro.xlsm");
  assert(cell(el, 1, "A") === "Header 1", "A1");
  // Content check: the package really contains a VBA project.
  const bytes = fs.readFileSync(path.join(vault, "macro.xlsm"));
  assert(bytes.includes(Buffer.from("xl/vbaProject.bin")), "fixture contains vbaProject.bin");
  await closeView(view);
});

await test("複数シート: シート切り替え", async () => {
  const { view, el, loading } = await openFile(app, "multi-sheet.xlsm");
  await loading;
  await expectWorkbook(el, "multi-sheet.xlsm");
  const select = el.querySelector("select");
  const options = Array.from(select.options).map((o) => o.value);
  assert(JSON.stringify(options) === JSON.stringify(["Sheet1", "シート2", "シート3"]), `sheets: ${options}`);
  select.value = "シート3";
  select.dispatchEvent(new dom.window.Event("change"));
  assert(cell(el, 1, "A") === "Header 3", `after switch A1=${cell(el, 1, "A")}`);
  assert(cell(el, 4, "A") === "Merged 3", "merged on sheet 3");
  assert(el.querySelector(".lop-sheet-info").textContent.startsWith("シート3"), "sheet info");
  await closeView(view);
});

await test("日本語フォルダ名・日本語ファイル名", async () => {
  const { view, el, loading } = await openFile(app, "日本語フォルダ/日本語ファイル名.xlsm");
  await loading;
  await expectWorkbook(el, "日本語");
  assert(cell(el, 1, "B") === "日本語の見出し", "B1");
  await closeView(view);
});

await test("空白・特殊文字を含むフォルダ名/ファイル名", async () => {
  const { view, el, loading } = await openFile(app, "folder with spaces & #/file name (1) [x] 'q' %20 +#.xlsm");
  await loading;
  await expectWorkbook(el, "special chars");
  assert(cell(el, 1, "A") === "Header 1", "A1");
  await closeView(view);
});

await test("ふりがな(rPh)を含む共有文字列は本文のみ表示", async () => {
  const { view, el, loading } = await openFile(app, "phonetic.xlsm");
  await loading;
  await expectWorkbook(el, "phonetic");
  assert(cell(el, 1, "A") === "東京", `A1=${cell(el, 1, "A")}`);
  await closeView(view);
});

// jsdom's XML parser is far slower than Chromium's, so the large-file test drives the same
// plugin view inside real Chromium (the engine Obsidian/Electron uses) through Playwright.
async function buildBrowserBundle() {
  const browserBundle = path.join(work, "plugin.browser.js");
  const shim = path.join(here, "node-shim.js");
  await esbuild.build({
    entryPoints: [path.join(here, "entry.js")],
    bundle: true,
    platform: "browser",
    format: "iife",
    globalName: "LOPE",
    target: "es2018",
    outfile: browserBundle,
    alias: { obsidian: path.join(here, "obsidian-stub.js"), fs: shim, os: shim, path: shim, url: shim, crypto: shim, child_process: shim },
    define: { "process.env": "{}", "process.platform": JSON.stringify("linux"), "process.pid": "1" },
    logLevel: "error"
  });
  return browserBundle;
}

async function withChromium(fn) {
  const { chromium } = require(require.resolve("playwright", { paths: [process.cwd(), "/opt/node-tools/node_modules"] }));
  const browserBundle = await buildBrowserBundle();
  const browser = await chromium.launch();
  try {
    return await fn(await browser.newPage(), browserBundle);
  } finally {
    await browser.close();
  }
}

async function openInChromium(vaultPath, settle = "table") {
  return withChromium(async (page, browserBundle) => {
    await page.route("http://lope.test/**", (route) => {
      const rel = decodeURIComponent(new URL(route.request().url()).pathname.slice(1));
      if (rel === "") return route.fulfill({ contentType: "text/html", body: "<!doctype html><body></body>" });
      if (rel === "plugin.js") return route.fulfill({ contentType: "text/javascript", body: fs.readFileSync(browserBundle) });
      return route.fulfill({ body: fs.readFileSync(path.join(vault, rel)) });
    });
    await page.goto("http://lope.test/");
    await page.addScriptTag({ url: "http://lope.test/plugin.js" });
    return await page.evaluate(async ({ vaultPath, viewType }) => {
      const { LocalOfficePreviewPlugin, obsidian } = window.LOPE;
      obsidian.installDomHelpers(window);
      const app = new obsidian.App("/vault");
      app.vault.readOverride = async (file) => (await fetch(`/${encodeURIComponent(file.path)}`)).arrayBuffer();
      const plugin = new LocalOfficePreviewPlugin(app, {});
      await plugin.onload();
      const file = new obsidian.TFile(vaultPath);
      const view = app.viewRegistry.viewByType[viewType](new obsidian.WorkspaceLeaf(app));
      document.body.appendChild(view.containerEl);
      const started = performance.now();
      await view.onLoadFile(file);
      const elapsed = performance.now() - started;
      const el = view.contentEl;
      const select = el.querySelector("select");
      let switchMs = null;
      if (select && select.options.length > 1) {
        const t = performance.now();
        select.value = select.options[1].value;
        select.dispatchEvent(new Event("change"));
        switchMs = performance.now() - t;
      }
      return {
        elapsed,
        switchMs,
        error: el.querySelector(".lop-error")?.textContent || null,
        info: el.querySelector(".lop-sheet-info")?.textContent || "",
        rows: el.querySelectorAll("table.lop-table tbody tr").length,
        a1: el.querySelector("table.lop-table tbody tr")?.children[1]?.textContent
      };
    }, { vaultPath, viewType: VIEW_TYPE });
  });
}

await test("大容量.xlsm (50,000行×20列, 約3.7MB): Chromium上で行/列制限内で表示", async () => {
  const result = await openInChromium("big.xlsm");
  assert(!result.error, result.error);
  assert(result.info.includes("showing 300/50000 rows"), result.info);
  assert(result.info.includes("20 columns"), result.info);
  assert(result.rows === 300, `300 rows rendered (${result.rows})`);
  assert(result.a1 === "R1C1 テキスト", `A1=${result.a1}`);
  console.log(`      big.xlsm open time in Chromium: ${Math.round(result.elapsed)} ms`);
  results.push({ name: `  (info) big.xlsm open time in Chromium: ${Math.round(result.elapsed)} ms`, status: "INFO" });
});

await test("Chromium上の通常.xlsm表示とシート切替 (Electron相当エンジンでの確認)", async () => {
  const result = await openInChromium("multi-sheet.xlsm");
  assert(!result.error, result.error);
  assert(result.info.startsWith("シート2"), result.info);
  assert(result.a1 === "Header 2", `A1 after switch=${result.a1}`);
});

await test("行/列制限の設定が反映される", async () => {
  plugin.settings.maxExcelRows = 5;
  plugin.settings.maxExcelColumns = 3;
  const { view, el, loading } = await openFile(app, "basic.xlsm");
  await loading;
  await expectWorkbook(el, "limits");
  assert(el.querySelectorAll("table.lop-table tbody tr").length === 5, "5 rows");
  assert(el.querySelectorAll("table.lop-table thead th").length === 4, "# + 3 columns");
  plugin.settings.maxExcelRows = 300;
  plugin.settings.maxExcelColumns = 80;
  await closeView(view);
});

await test("Copy Text: .xlsm の選択シートをタブ区切りでコピー", async () => {
  const { view, el, loading } = await openFile(app, "multi-sheet.xlsm");
  await loading;
  await expectWorkbook(el, "copy");
  const select = el.querySelector("select");
  select.value = "シート2";
  select.dispatchEvent(new dom.window.Event("change"));
  clipboard.text = "";
  button(el, "Copy Text").click();
  await waitFor(() => clipboard.text, 5000, `clipboard (notices: ${obsidian.notices.slice(-2).join(" / ")}, status: ${el.querySelector(".lop-status")?.textContent})`).catch((e) => { throw new Error(`${e.message} notices=${obsidian.notices.slice(-2).join(" / ")} status=${el.querySelector(".lop-status")?.textContent}`); });
  assert(clipboard.text.startsWith("[シート2]\nHeader 2\t日本語の見出し"), clipboard.text.slice(0, 60));
  const lines = clipboard.text.split("\n");
  assert(lines[3] === "", "empty row 3 copied as an empty line (original plugin crashed here)");
  assert(lines[4].startsWith("Merged 2"), `merged row: ${lines[4]}`);
  await closeView(view);
});

for (const [file, expectedMessage] of [
  ["broken/truncated.xlsm", "could not be read as an Excel workbook"],
  ["broken/random.xlsm", "could not be read as an Excel workbook"],
  ["broken/empty.xlsm", "empty (0 bytes)"],
  ["broken/encrypted.xlsm", "password-protected"],
  ["broken/badxml.xlsm", "malformed XML"]
]) {
  await test(`破損ファイル: ${file} はエラー表示(原因+対処+Retry)でフリーズしない`, async () => {
    const before = logs.length;
    const { view, el, loading } = await openFile(app, file);
    await loading;
    const error = await waitFor(() => el.querySelector(".lop-error"), 5000, "error");
    assert(error.textContent.includes(expectedMessage), `message: ${error.textContent}`);
    assert(error.querySelectorAll("p").length >= 2, "cause and remedy shown");
    assert(button(el, "Retry"), "Retry button");
    assert(logs.slice(before).some((l) => l.level === "error" && l.text.includes(PLUGIN_ID)), "error logged to console");
    await closeView(view);
  });
}

// --- OneDrive / Files On-Demand simulation (slow, failing, hanging reads) ---------------
await test("OneDrive模擬: 取得に時間がかかる場合は読み込み中表示の後にプレビュー", async () => {
  plugin.fileReadSlowMs = 50;
  app.vault.readOverride = async (file) => {
    await sleep(400);
    const data = fs.readFileSync(path.join(vault, file.path));
    return data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
  };
  const { view, el, loading } = await openFile(app, "OneDrive - Contoso/Docs/cloud.xlsm");
  await waitFor(() => el.textContent.includes("Waiting for the file to become available"), 3000, "waiting message");
  assert(el.textContent.includes("OneDrive"), "mentions OneDrive");
  await loading;
  await expectWorkbook(el, "slow cloud read");
  assert(cell(el, 1, "A") === "Header 1", "A1 after download");
  app.vault.readOverride = null;
  plugin.fileReadSlowMs = 2000;
  await closeView(view);
});

await test("OneDrive模擬: 取得できない(タイムアウト)場合は原因と対処を表示し、自動リトライしない", async () => {
  plugin.fileReadSlowMs = 50;
  plugin.fileReadTimeoutMs = 400;
  app.vault.readOverride = () => new Promise(() => {}); // never completes (provider hung)
  app.readCalls.length = 0;
  const { view, el, loading } = await openFile(app, "OneDrive - Contoso/Docs/cloud.xlsm");
  await loading;
  const error = await waitFor(() => el.querySelector(".lop-error"), 3000, "timeout error");
  assert(error.textContent.includes("did not finish within"), error.textContent);
  assert(error.textContent.includes("Always keep on this device") || error.textContent.includes("Keep Downloaded"), "remedy");
  const callsAtError = app.readCalls.length;
  await sleep(1000);
  assert(app.readCalls.length === callsAtError, `no automatic retry (calls ${callsAtError} -> ${app.readCalls.length})`);
  // Manual retry works once the file is available.
  app.vault.readOverride = null;
  button(el, "Retry").click();
  await expectWorkbook(el, "manual retry");
  assert(cell(el, 1, "A") === "Header 1", "A1 after manual retry");
  plugin.fileReadSlowMs = 2000;
  plugin.fileReadTimeoutMs = 120000;
  await closeView(view);
});

for (const [code, expected] of [
  ["UNKNOWN", "could not be downloaded"],
  ["EIO", "could not be downloaded"],
  ["EDEADLK", "could not be downloaded"],
  ["ENOENT", "moved, renamed or deleted"],
  ["EACCES", "blocked access"],
  ["EBUSY", "Close the file"]
]) {
  await test(`OneDrive模擬: 読み込みエラー ${code} の原因と対処を表示`, async () => {
    app.vault.readOverride = async () => {
      const error = new Error(`${code}: simulated, read`);
      error.code = code;
      throw error;
    };
    const { view, el, loading } = await openFile(app, "OneDrive - Contoso/Docs/cloud.xlsm");
    await loading;
    const error = await waitFor(() => el.querySelector(".lop-error"), 3000, "error");
    assert(error.textContent.includes(code), `code shown: ${error.textContent}`);
    assert(error.textContent.includes(expected), `hint: ${error.textContent}`);
    app.vault.readOverride = null;
    await closeView(view);
  });
}

// --- PDF preview through LibreOffice ---------------------------------------------------
async function expectPdf(el, label, timeoutMs = 150000) {
  await waitFor(() => el.querySelector("iframe.lop-pdf") || el.querySelector(".lop-error"), timeoutMs, `${label} pdf`);
  const error = el.querySelector(".lop-error");
  assert(!error, `${label}: ${error && error.textContent}`);
  const iframe = el.querySelector("iframe.lop-pdf");
  assert(iframe.getAttribute("src").startsWith("blob:"), "pdf blob url");
}

function cachedPdfs() {
  const dir = plugin.getCacheDir();
  return fs.existsSync(dir) ? fs.readdirSync(dir).filter((name) => name.endsWith(".pdf")) : [];
}

await test("PDFプレビュー: .xlsm を LibreOffice で一時PDF化して表示", async () => {
  const { view, el, loading } = await openFile(app, "macro.xlsm");
  await loading;
  await expectWorkbook(el, "macro.xlsm");
  button(el, "PDF Preview").click();
  await expectPdf(el, "xlsm");
  const pdfs = cachedPdfs();
  assert(pdfs.length >= 1, "cached pdf exists");
  const pdfPath = path.join(plugin.getCacheDir(), pdfs[0]);
  assert(fs.readFileSync(pdfPath).subarray(0, 4).toString() === "%PDF", "valid pdf header");
  assert(!pdfPath.startsWith(vault), "pdf is outside the vault");
  assert(!fs.existsSync(path.join(plugin.getCacheDir(), "work")) || fs.readdirSync(path.join(plugin.getCacheDir(), "work")).length === 0, "temporary work files removed");
  try {
    const pdfText = execFileSync("pdftotext", [pdfPath, "-"], { encoding: "utf8" });
    assert(pdfText.includes("Header 1"), "pdf contains cell text");
  } catch (error) {
    if (error.code !== "ENOENT") throw error;
  }
  await closeView(view);
}, { skip: !hasSoffice });

await test("PDFプレビュー: 日本語・特殊文字パスの .xlsm", async () => {
  for (const file of ["日本語フォルダ/日本語ファイル名.xlsm", "folder with spaces & #/file name (1) [x] 'q' %20 +#.xlsm", "UPPER CASE.XLSM"]) {
    const { view, el, loading } = await openFile(app, file);
    await loading;
    await expectWorkbook(el, file);
    button(el, "PDF Preview").click();
    await expectPdf(el, file);
    await closeView(view);
  }
}, { skip: !hasSoffice });

await test("PDFプレビュー: 同時要求は1回の変換に集約される", async () => {
  const file = new obsidian.TFile("multi-sheet.xlsm");
  const [a, b] = await Promise.all([plugin.convertOfficeToPdf(file, true), plugin.convertOfficeToPdf(file, true)]);
  assert(a === b && fs.existsSync(a), "same pdf");
}, { skip: !hasSoffice });

await test("PDFプレビュー: 破損 .xlsm でも変換が終了しフリーズしない", async () => {
  // LibreOffice may import unreadable bytes as plain text and still produce a PDF, or fail.
  // Either way the call must settle and clean up.
  for (const name of ["broken/random.xlsm", "broken/truncated.xlsm", "broken/empty.xlsm"]) {
    const file = new obsidian.TFile(name);
    let outcome = "pdf";
    try {
      await plugin.convertOfficeToPdf(file, true);
    } catch (error) {
      outcome = `error: ${error.message.split("\n")[0]}`;
    }
    console.log(`      ${name}: ${outcome}`);
  }
  assert(!fs.existsSync(path.join(plugin.getCacheDir(), "work")) || fs.readdirSync(path.join(plugin.getCacheDir(), "work")).length === 0, "work dir cleaned after failure");
}, { skip: !hasSoffice });

await test("PDFプレビュー: 元ファイル取得のタイムアウト（OneDrive模擬）", async () => {
  plugin.fileReadTimeoutMs = 300;
  const target = path.join(vault, "OneDrive - Contoso/Docs/cloud.xlsm");
  const originalReadFile = fs.promises.readFile;
  fs.promises.readFile = (p, ...rest) => (p === target ? new Promise(() => {}) : originalReadFile.call(fs.promises, p, ...rest));
  try {
    let message = "";
    try {
      await plugin.convertOfficeToPdf(new obsidian.TFile("OneDrive - Contoso/Docs/cloud.xlsm"), true);
    } catch (error) {
      message = `${error.message} ${error.hint}`;
    }
    assert(message.includes("did not finish within"), message);
    assert(message.includes("OneDrive"), message);
  } finally {
    fs.promises.readFile = originalReadFile;
    plugin.fileReadTimeoutMs = 120000;
  }
});

// --- Macro safety -------------------------------------------------------------------
function buildOdsWithOnLoadMacro(markerPath) {
  const basic = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">Sub Main
  Dim n As Integer
  n = FreeFile()
  Open "${markerPath}" For Output As #n
  Print #n, "macro executed"
  Close #n
End Sub
</script:module>`;
  const content = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dom="http://www.w3.org/2001/xml-events" office:version="1.3">
<office:scripts><office:event-listeners><script:event-listener script:language="ooo:script" script:event-name="dom:load" xlink:href="vnd.sun.star.script:Standard.Module1.Main?language=Basic&amp;location=document" xlink:type="simple"/></office:event-listeners></office:scripts>
<office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="string"><text:p>macro test</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
  const manifest = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
<manifest:file-entry manifest:full-path="Basic/script-lc.xml" manifest:media-type="text/xml"/>
<manifest:file-entry manifest:full-path="Basic/Standard/script-lb.xml" manifest:media-type="text/xml"/>
<manifest:file-entry manifest:full-path="Basic/Standard/Module1.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;
  const libraries = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE library:libraries PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "libraries.dtd">
<library:libraries xmlns:library="http://openoffice.org/2000/library" xmlns:xlink="http://www.w3.org/1999/xlink"><library:library library:name="Standard" library:link="false"/></library:libraries>`;
  const library = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">
<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard" library:readonly="false" library:passwordprotected="false"><library:element library:name="Module1"/></library:library>`;
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
    "content.xml": strToU8(content),
    "META-INF/manifest.xml": strToU8(manifest),
    "Basic/script-lc.xml": strToU8(libraries),
    "Basic/Standard/script-lb.xml": strToU8(library),
    "Basic/Standard/Module1.xml": strToU8(basic)
  });
}

await test("マクロ安全性: 変換用LibreOfficeプロファイルでマクロ無効化設定が書き込まれる", async () => {
  const profileDir = await plugin.prepareLibreOfficeProfile();
  const xcu = fs.readFileSync(path.join(profileDir, "user", "registrymodifications.xcu"), "utf8");
  for (const needle of [
    '"MacroSecurityLevel" oor:op="fuse"><value>3<',
    '"DisableMacrosExecution" oor:op="fuse"><value>true<',
    'Office.Calc/Filter/Import/VBA"><prop oor:name="Load" oor:op="fuse"><value>false<',
    'Office.Calc/Filter/Import/VBA"><prop oor:name="Executable" oor:op="fuse"><value>false<',
    'Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>1<'
  ]) {
    assert(xcu.includes(needle), `profile contains ${needle}`);
  }
});

await test("マクロ安全性: OnLoadマクロ付き文書を本プラグイン経由で変換してもマクロが実行されない", async () => {
  const dir = path.join(work, "macro-test");
  fs.mkdirSync(dir, { recursive: true });
  const controlMarker = path.join(dir, "control-marker.txt");
  const pluginMarker = path.join(dir, "plugin-marker.txt");

  // Control: a deliberately unsafe profile (macro security "Low") must execute the macro,
  // proving the test document really auto-runs code on load.
  const unsafeProfile = path.join(dir, "unsafe-profile");
  fs.mkdirSync(path.join(unsafeProfile, "user"), { recursive: true });
  fs.writeFileSync(path.join(unsafeProfile, "user", "registrymodifications.xcu"), `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>0</value></prop></item>
</oor:items>`);
  const controlDoc = path.join(dir, "control.ods");
  fs.writeFileSync(controlDoc, buildOdsWithOnLoadMacro(controlMarker));
  execFileSync("soffice", [`-env:UserInstallation=file://${unsafeProfile}`, "--headless", "--convert-to", "pdf", "--outdir", dir, controlDoc], { stdio: "ignore", timeout: 120000 });
  const controlExecuted = fs.existsSync(controlMarker);

  // Plugin conversion path (hardened profile).
  const pluginDoc = path.join(dir, "plugin.ods");
  fs.writeFileSync(pluginDoc, buildOdsWithOnLoadMacro(pluginMarker));
  await plugin.convertWithLibreOffice(pluginDoc, dir);
  assert(fs.existsSync(path.join(dir, "plugin.pdf")), "plugin conversion produced a PDF");
  assert(!fs.existsSync(pluginMarker), "macro must NOT run in the plugin's conversion");
  if (!controlExecuted) {
    console.log("      note: control document did not execute its macro in this LibreOffice build; the negative result is still valid but less conclusive.");
    results.push({ name: "  (info) macro control experiment did not execute", status: "INFO" });
  } else {
    results.push({ name: "  (info) macro control experiment executed (test is effective)", status: "INFO" });
  }
}, { skip: !hasSoffice });

await test("マクロ安全性: 本プラグインのLibreOfficeプロファイルでは.xlsmのVBAを実行可能コードとして読み込まない (既定プロファイルとの対照)", async () => {
  const dir = path.join(work, "vba-import-test");
  fs.mkdirSync(path.join(dir, "default-out"), { recursive: true });
  fs.mkdirSync(path.join(dir, "plugin-out"), { recursive: true });
  const input = path.join(dir, "macro.xlsm");
  fs.copyFileSync(path.join(vault, "macro.xlsm"), input);
  const toOds = (profileUrl, outDir) => execFileSync("soffice", [`-env:UserInstallation=${profileUrl}`, "--headless", "--convert-to", "ods", "--outdir", outDir, input], { stdio: "ignore", timeout: 120000 });
  const basicOf = (odsPath) => {
    const listing = execFileSync("python3", ["-c", "import sys,zipfile;z=zipfile.ZipFile(sys.argv[1]);print('\\n'.join(n+'\\t'+(z.read(n).decode('utf-8','replace') if n.startswith('Basic/') else '') for n in z.namelist()))", odsPath], { encoding: "utf8" });
    return listing;
  };
  // Control: a fresh default LibreOffice profile imports the VBA module.
  toOds(`file://${path.join(dir, "default-profile")}`, path.join(dir, "default-out"));
  const defaultBasic = basicOf(path.join(dir, "default-out", "macro.ods"));
  const executable = /^\s*Sub say_hello\(\)/m;
  assert(executable.test(defaultBasic), "control: default profile imports VBA as executable Basic (test is effective)");
  // Plugin profile: VBA code is not imported at all, so it cannot run.
  const profileDir = await plugin.prepareLibreOfficeProfile();
  toOds(`file://${profileDir}`, path.join(dir, "plugin-out"));
  const pluginBasic = basicOf(path.join(dir, "plugin-out", "macro.ods"));
  assert(!executable.test(pluginBasic), "plugin profile must not import VBA as executable code");
  if (pluginBasic.includes("say_hello")) {
    assert(/Rem Sub say_hello\(\)/.test(pluginBasic), "VBA source is only kept as comments");
  }
}, { skip: !hasSoffice });

await test("マクロ安全性: Desktop Office(COM)スクリプトでマクロ強制無効化・リンク更新なし", async () => {
  // The COM path only runs on Windows; here we inspect the generated PowerShell script.
  const source = fs.readFileSync(path.join(root, "main.ts"), "utf8");
  assert(source.includes("$candidate.AutomationSecurity = 3"), "AutomationSecurity ForceDisable");
  assert(source.includes("$app.Workbooks.Open($inputPath, 0, $true)"), "UpdateLinks=0, ReadOnly");
  assert(source.includes('MACRO_ENABLED_EXTENSIONS = ["xlsm"]'), "xlsm requires macro disable");
});

// --- Regression: formats of the original plugin -------------------------------------
await test("回帰: .xlsx 高速プレビューとシート切り替え", async () => {
  const { view, el, loading } = await openFile(app, "regression/basic.xlsx");
  await loading;
  await expectWorkbook(el, "xlsx");
  assert(cell(el, 1, "A") === "Header 1", "A1");
  assert(el.querySelector("select").options.length === 2, "2 sheets");
  await closeView(view);
});

await test("回帰: .txt / .log テキスト表示と Copy Text", async () => {
  for (const [file, expected] of [["regression/note.txt", "plain text 日本語"], ["regression/app.log", "INFO started"]]) {
    const { view, el, loading } = await openFile(app, file);
    await loading;
    await waitFor(() => el.querySelector("pre.lop-text"), 5000, file);
    assert(el.querySelector("pre.lop-text").textContent.includes(expected), file);
    clipboard.text = "";
    button(el, "Copy Text").click();
    await waitFor(() => clipboard.text, 5000, "clipboard");
    assert(clipboard.text.includes(expected), "copied");
    await closeView(view);
  }
});

await test("回帰: .docx テキストプレビュー", async () => {
  const { view, el, loading } = await openFile(app, "regression/note.docx");
  await loading;
  await waitFor(() => el.querySelector("pre.lop-docx-text") || el.querySelector(".lop-error"), 5000, "docx");
  assert(el.querySelector("pre.lop-docx-text").textContent.includes("plain text 日本語"), "docx text");
  await closeView(view);
});

await test("回帰: .pptx Copy Text", async () => {
  const { view, el } = await openFile(app, "regression/deck.pptx");
  clipboard.text = "";
  button(el, "Copy Text").click();
  await waitFor(() => clipboard.text, 5000, "clipboard");
  assert(clipboard.text.includes("Slide title") && clipboard.text.includes("Bullet 日本語"), clipboard.text);
  await closeView(view);
});

for (const file of ["regression/basic.xls", "regression/note.doc", "regression/deck.pptx", "regression/deck.ppt"]) {
  await test(`回帰: ${file} は自動でPDFプレビュー`, async () => {
    const { view, el, loading } = await openFile(app, file);
    await loading;
    await expectPdf(el, file);
    await closeView(view);
  }, { skip: !hasSoffice });
}

await test("回帰: .xlsx の PDF Preview ボタン", async () => {
  const { view, el, loading } = await openFile(app, "regression/basic.xlsx");
  await loading;
  await expectWorkbook(el, "xlsx");
  button(el, "PDF Preview").click();
  await expectPdf(el, "xlsx pdf");
  await closeView(view);
}, { skip: !hasSoffice });

await runOfficeEmbedTests({
  test, assert, waitFor, sleep, require, dom, obsidian, LOPE, app, plugin, loadPlugin, work, vault, here, hasSoffice, logs, withChromium, shellCalls
});

// --- Settings, commands, lifecycle -----------------------------------------------------
await test("設定: 既存3項目の表示と保存", async () => {
  const tab = plugin.settingTabs[0];
  tab.display();
  const names = text(tab.containerEl, ".setting-item-name");
  assert(JSON.stringify(names) === JSON.stringify([
    "Language",
    "PDF conversion engine",
    "LibreOffice soffice path",
    "Excel fast preview row limit",
    "Excel fast preview column limit",
    "Inline preview height",
    "Open buttons on PDF embeds",
    "PDF cache"
  ]), `settings: ${names}`);
  const inputs = tab.containerEl.querySelectorAll("input");
  inputs[0].value = " /opt/libreoffice/program/soffice ";
  inputs[0].dispatchEvent(new dom.window.Event("input"));
  inputs[1].value = "120";
  inputs[1].dispatchEvent(new dom.window.Event("input"));
  inputs[2].value = "abc"; // invalid -> default
  inputs[2].dispatchEvent(new dom.window.Event("input"));
  await sleep(10);
  assert(plugin._data.sofficePath === "/opt/libreoffice/program/soffice", "soffice path saved trimmed");
  assert(plugin._data.maxExcelRows === 120, "row limit saved");
  assert(plugin._data.maxExcelColumns === 80, "invalid column limit falls back to default");
  plugin.settings.sofficePath = "";
  plugin.settings.maxExcelRows = 300;
  await plugin.saveSettings();
});

await test("コマンド: Refresh / Clear temporary PDF cache", async () => {
  const ids = plugin.commands.map((c) => c.id);
  assert(ids.includes("refresh-current-preview") && ids.includes("clear-temp-cache"), ids.join(","));
  plugin.commands.find((c) => c.id === "clear-temp-cache").callback();
  assert(!fs.existsSync(plugin.getCacheDir()), "cache removed");
  assert(obsidian.notices.some((n) => n.includes("Local Office Preview Enhanced cache cleared")), "notice");
});

await test("一時ファイル: 中断残骸・古いPDFを起動時クリーンアップで削除", async () => {
  const cacheDir = plugin.getCacheDir();
  fs.mkdirSync(path.join(cacheDir, "work", "stale"), { recursive: true });
  fs.writeFileSync(path.join(cacheDir, "work", "stale", "input.xlsm"), "x");
  fs.writeFileSync(path.join(cacheDir, "half.pdf.123.tmp"), "x");
  const oldPdf = path.join(cacheDir, "old.pdf");
  const newPdf = path.join(cacheDir, "new.pdf");
  fs.writeFileSync(oldPdf, "%PDF");
  fs.writeFileSync(newPdf, "%PDF");
  fs.mkdirSync(path.join(cacheDir, "work", "running"), { recursive: true });
  const old = new Date(Date.now() - 40 * 24 * 3600 * 1000);
  const twoHours = new Date(Date.now() - 2 * 3600 * 1000);
  fs.utimesSync(oldPdf, old, old);
  fs.utimesSync(path.join(cacheDir, "work", "stale"), twoHours, twoHours);
  fs.utimesSync(path.join(cacheDir, "half.pdf.123.tmp"), twoHours, twoHours);
  await plugin.cleanupTempFiles();
  assert(!fs.existsSync(path.join(cacheDir, "work", "stale")), "stale work dir removed");
  assert(fs.existsSync(path.join(cacheDir, "work", "running")), "recent work dir (running conversion) kept");
  assert(!fs.existsSync(path.join(cacheDir, "half.pdf.123.tmp")), "tmp removed");
  assert(!fs.existsSync(oldPdf), "old pdf removed");
  assert(fs.existsSync(newPdf), "recent pdf kept");
});

await test("ライフサイクル: 無効化で登録解除、再有効化・再起動で設定を引き継ぐ", async () => {
  await plugin.saveData({ ...plugin.settings, maxExcelRows: 42 });
  const saved = plugin._data;
  plugin.unload();
  assert(!app.viewRegistry.isExtensionRegistered("xlsm"), "xlsm unregistered after disable");
  assert(!app.viewRegistry.viewByType[VIEW_TYPE], "view unregistered");
  assert(!app.embedRegistry.isExtensionRegistered("xlsx"), "inline preview unregistered");
  assert(!document.querySelector(".local-office-pdf-embed-actions"), "PDF embed buttons removed");
  const reloaded = await loadPlugin(app, saved); // enable again
  assert(app.viewRegistry.getTypeByExtension("xlsm") === VIEW_TYPE, "xlsm registered after enable");
  assert(app.embedRegistry.isExtensionRegistered("xlsm"), "inline preview registered after enable");
  assert(reloaded.settings.maxExcelRows === 42, "settings kept");
  reloaded.unload();
  // "Restart": a fresh app instance with the persisted data.
  const freshApp = new obsidian.App(vault);
  const restarted = await loadPlugin(freshApp, saved);
  const { view, el, loading } = await openFile(freshApp, "basic.xlsm");
  await loading;
  await expectWorkbook(el, "after restart");
  assert(el.querySelectorAll("table.lop-table tbody tr").length === 10, "row limit 42 applies (10 rows in sheet)");
  await closeView(view);
  restarted.unload();
});

await test("オリジナル版と同時有効化: 重複拡張子は警告ログでスキップし、xlsm は登録される", async () => {
  const sharedApp = new obsidian.App(vault);
  // Simulate the original plugin being loaded first.
  sharedApp.viewRegistry.registerView("local-office-preview-view", () => null);
  sharedApp.viewRegistry.registerExtensions(["ppt", "pptx", "pps", "ppsx", "xls", "xlsx", "doc", "docx", "txt", "log"], "local-office-preview-view");
  const before = logs.length;
  const enhanced = await loadPlugin(sharedApp);
  assert(sharedApp.viewRegistry.getTypeByExtension("xlsm") === VIEW_TYPE, "xlsm handled by enhanced");
  assert(sharedApp.viewRegistry.getTypeByExtension("xlsx") === "local-office-preview-view", "xlsx stays with original");
  const warnings = logs.slice(before).filter((l) => l.level === "warn" && l.text.includes("Could not register"));
  assert(warnings.length === 10, `10 conflict warnings, got ${warnings.length}`);
  enhanced.unload();
});

// --- Japanese display ---------------------------------------------------------------
await test("日本語表示: 設定で「日本語」を選ぶと設定画面と開いているプレビューが日本語になる", async () => {
  const jaApp = new obsidian.App(vault);
  const jaPlugin = await loadPlugin(jaApp);
  const { view, el, loading } = await openFile(jaApp, "multi-sheet.xlsm");
  await loading;
  await expectWorkbook(el, "before switch");
  assert(button(el, "Copy Text"), "English before switching");

  const tab = jaPlugin.settingTabs[0];
  tab.display();
  const languageSelect = tab.containerEl.querySelector("select");
  assert(JSON.stringify(Array.from(languageSelect.options).map((o) => o.value)) === JSON.stringify(["auto", "en", "ja"]), "language options");
  languageSelect.value = "ja";
  languageSelect.dispatchEvent(new dom.window.Event("change"));
  await sleep(20);
  assert(jaPlugin._data.language === "ja", "language saved");
  const names = text(tab.containerEl, ".setting-item-name");
  assert(JSON.stringify(names) === JSON.stringify([
    "表示言語",
    "PDF 変換エンジン",
    "LibreOffice soffice のパス",
    "Excel 高速プレビューの最大行数",
    "Excel 高速プレビューの最大列数",
    "埋め込みプレビューの高さ",
    "PDF の埋め込みに開くボタンを表示",
    "PDF キャッシュ"
  ]), `settings: ${names}`);
  assert(tab.containerEl.textContent.includes("このプラグインは閲覧専用で"), "footer in Japanese");

  // The open preview is re-rendered in Japanese.
  await waitFor(() => button(el, "テキストをコピー"), 5000, "Japanese toolbar");
  await expectWorkbook(el, "after switch");
  assert(button(el, "PDFプレビュー"), "PDF button in Japanese");
  assert(el.querySelector(".lop-sheet-info").textContent === "Sheet1 · 10 行中 10 行を表示 · 6 列", el.querySelector(".lop-sheet-info").textContent);
  assert(el.querySelector(".lop-status").textContent.startsWith("Excel 高速プレビュー:"), "status in Japanese");
  await closeView(view);

  // Error messages and remedies are Japanese as well.
  const broken = await openFile(jaApp, "broken/encrypted.xlsm");
  await broken.loading;
  const error = await waitFor(() => broken.el.querySelector(".lop-error"), 5000, "error");
  assert(error.textContent.includes("プレビューに失敗しました。"), error.textContent);
  assert(error.textContent.includes("パスワードで保護"), error.textContent);
  assert(button(broken.el, "再試行"), "retry button in Japanese");
  await closeView(broken.view);

  jaPlugin.fileReadSlowMs = 50;
  jaPlugin.fileReadTimeoutMs = 300;
  jaApp.vault.readOverride = () => new Promise(() => {});
  const cloud = await openFile(jaApp, "OneDrive - Contoso/Docs/cloud.xlsm");
  await waitFor(() => cloud.el.textContent.includes("ファイルが利用可能になるのを待っています"), 3000, "Japanese waiting message");
  await cloud.loading;
  const timeout = await waitFor(() => cloud.el.querySelector(".lop-error"), 3000, "timeout");
  assert(timeout.textContent.includes("秒以内にファイルの読み込みが完了しませんでした"), timeout.textContent);
  assert(timeout.textContent.includes("このデバイス上に常に保持する"), timeout.textContent);
  jaApp.vault.readOverride = null;
  await closeView(cloud.view);

  // Restart: the saved language applies, including command names.
  const saved = jaPlugin._data;
  jaPlugin.unload();
  const restarted = await loadPlugin(new obsidian.App(vault), saved);
  const commandNames = restarted.commands.map((c) => c.name);
  assert(commandNames.includes("現在のプレビューを更新") && commandNames.includes("一時PDFキャッシュを削除"), commandNames.join(","));
  restarted.unload();
});

await test("日本語表示: 「自動」は Obsidian の言語設定(ja / en)に従う", async () => {
  window.localStorage.setItem("language", "ja");
  const autoJa = await loadPlugin(new obsidian.App(vault), { language: "auto" });
  assert(autoJa.commands.some((c) => c.name === "現在のプレビューを更新"), "auto -> Japanese when Obsidian is Japanese");
  autoJa.settingTabs[0].display();
  assert(text(autoJa.settingTabs[0].containerEl, ".setting-item-name")[0] === "表示言語", "settings in Japanese");
  autoJa.unload();
  window.localStorage.setItem("language", "en");
  const autoEn = await loadPlugin(new obsidian.App(vault), { language: "auto" });
  assert(autoEn.commands.some((c) => c.name === "Refresh current preview"), "auto -> English when Obsidian is English");
  autoEn.unload();
  window.localStorage.removeItem("language");
  // Obsidian 1.12 with a Japanese OS and no language chosen: nothing in localStorage,
  // getLanguage() returns "ja" (the reported bug).
  globalThis.__stubOsLanguage = "ja-JP";
  const autoOs = await loadPlugin(new obsidian.App(vault), { language: "auto" });
  assert(autoOs.commands.some((c) => c.name === "現在のプレビューを更新"), "auto -> Japanese when Obsidian follows a Japanese OS");
  autoOs.unload();
  globalThis.__stubOsLanguage = undefined;
  // An explicit choice wins over Obsidian's language.
  window.localStorage.setItem("language", "ja");
  const forcedEn = await loadPlugin(new obsidian.App(vault), { language: "en" });
  assert(forcedEn.commands.some((c) => c.name === "Refresh current preview"), "explicit English");
  forcedEn.unload();
  window.localStorage.removeItem("language");
  // Back to the default (English in this environment) for any later test.
  const reset = await loadPlugin(new obsidian.App(vault));
  reset.unload();
});

await test("安全性: テスト全体を通して Vault 内の元ファイルが一切変更されていない", async () => {
  assert(hashTree(vault) === vaultHashBefore, "vault content/mtime unchanged");
});

// ---------------------------------------------------------------------------
const failed = results.filter((r) => r.status === "FAIL");
const passed = results.filter((r) => r.status === "PASS");
const skipped = results.filter((r) => r.status === "SKIP");
console.log(`\n${passed.length} passed, ${failed.length} failed, ${skipped.length} skipped`);
const reportPath = process.env.LOPE_REPORT;
if (reportPath) {
  fs.writeFileSync(reportPath, JSON.stringify(results.map(({ name, status, ms, error }) => ({ name, status, ms, error: error ? String(error.message || error) : undefined })), null, 2));
}
fs.rmSync(work, { recursive: true, force: true });
process.exit(failed.length ? 1 : 0);
