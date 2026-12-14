// Tests for the Microsoft Office PDF engine, engine selection and inline (embed) previews.
// Imported by run-tests.mjs, which passes its helpers in.
import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";

export async function runOfficeEmbedTests(ctx) {
  const { test, assert, waitFor, sleep, require, dom, obsidian, LOPE, app, plugin, loadPlugin, work, vault, here, hasSoffice, logs, shellCalls } = ctx;
  const { embed, officeCom, ConcurrencyLimiter } = LOPE;

  const pwsh = (() => {
    for (const candidate of [process.env.LOPE_PWSH, "pwsh"].filter(Boolean)) {
      try {
        execFileSync(candidate, ["-NoLogo", "-NoProfile", "-Command", "exit 0"], { stdio: "ignore" });
        return candidate;
      } catch {
        // try next
      }
    }
    return null;
  })();

  // --- Engine selection -------------------------------------------------------------
  await test("変換エンジン: 設定・OS・Office検出結果に応じた変換順序 (Auto は MS Office 優先)", async () => {
    const originalConverter = plugin.officeConverter;
    const originalPlatform = Object.getOwnPropertyDescriptor(process, "platform");
    const originalEngine = plugin.settings.pdfEngine;
    const plan = async (engine, platform, available) => {
      Object.defineProperty(process, "platform", { value: platform, configurable: true });
      plugin.settings.pdfEngine = engine;
      plugin.officeConverter = new officeCom.MicrosoftOfficeConverter({ timeoutMs: 1000, platform, detect: async () => available });
      return (await plugin.getConversionPlan("excel")).join(",");
    };
    try {
      assert((await plan("auto", "win32", true)) === "msoffice,libreoffice", "auto + Windows + Office");
      assert((await plan("auto", "win32", false)) === "libreoffice,legacy-com", "auto + Windows without Office");
      assert((await plan("auto", "darwin", false)) === "libreoffice", "auto + macOS");
      assert((await plan("auto", "linux", false)) === "libreoffice", "auto + Linux");
      assert((await plan("msoffice", "win32", true)) === "msoffice", "msoffice");
      assert((await plan("msoffice", "darwin", false)) === "msoffice", "msoffice on macOS (error later)");
      assert((await plan("libreoffice", "win32", true)) === "libreoffice", "libreoffice");
    } finally {
      Object.defineProperty(process, "platform", originalPlatform);
      plugin.officeConverter = originalConverter;
      plugin.settings.pdfEngine = originalEngine;
    }
  });

  await test("変換エンジン: 不正な設定値は Auto に、埋め込み高さは既定値に戻る (既存設定との互換)", async () => {
    const testApp = new obsidian.App(vault);
    const p = await loadPlugin(testApp, { sofficePath: "", maxExcelRows: 50, pdfEngine: "wps", embedHeight: "abc" });
    assert(p.settings.pdfEngine === "auto", `engine ${p.settings.pdfEngine}`);
    assert(p.settings.embedHeight === 500, `height ${p.settings.embedHeight}`);
    assert(p.settings.maxExcelRows === 50, "existing setting kept");
    const old = await loadPlugin(new obsidian.App(vault), { sofficePath: "/x/soffice", maxExcelRows: 10, maxExcelColumns: 5 });
    assert(old.settings.pdfEngine === "auto" && old.settings.embedHeight === 500, "1.1.x settings get defaults");
    assert(old.settings.sofficePath === "/x/soffice", "1.1.x soffice path kept");
    p.unload();
    old.unload();
  });

  await test("変換エンジン: Windows 以外で Microsoft Office を指定すると分かりやすいエラー (失敗は短時間キャッシュ、再試行で再実行)", async () => {
    plugin.settings.pdfEngine = "msoffice";
    const file = new obsidian.TFile("regression/basic.xlsx");
    let calls = 0;
    const original = plugin.officeConverter.convert.bind(plugin.officeConverter);
    plugin.officeConverter.convert = async (...args) => {
      calls += 1;
      return original(...args);
    };
    try {
      let message = "";
      await plugin.convertOfficeToPdf(file, false).catch((error) => (message = error.message));
      assert(message.includes("only available on Windows"), message);
      assert(message.includes("LibreOffice"), `remedy mentions LibreOffice: ${message}`);
      assert(calls === 1, `one attempt (${calls})`);
      // The same failure is reused instead of converting again (many embeds / re-renders).
      let second = "";
      await plugin.convertOfficeToPdf(file, false).catch((error) => (second = error.message));
      assert(second === message && calls === 1, `failure cached (${calls})`);
      // Retry (force) tries again.
      await plugin.convertOfficeToPdf(file, true).catch(() => undefined);
      assert(calls === 2, `forced retry converts again (${calls})`);
    } finally {
      plugin.officeConverter.convert = original;
      plugin.settings.pdfEngine = "auto";
    }
  });

  await test("変換エンジン: どのエンジンも使えない場合は導入方法を含むエラー", async () => {
    const originalPath = process.env.PATH;
    process.env.PATH = "/nonexistent-lope-path";
    try {
      let message = "";
      await plugin.convertOfficeToPdf(new obsidian.TFile("regression/note.docx"), true).catch((error) => (message = error.message));
      assert(message.startsWith("No PDF conversion engine is available."), message);
      assert(message.includes("Install LibreOffice"), message);
      assert(message.includes("LibreOffice (soffice) was not found."), message);
    } finally {
      process.env.PATH = originalPath;
    }
  });

  // --- Cache, de-duplication and concurrency -----------------------------------------
  await test("同時実行制限: ConcurrencyLimiter は上限を超えず FIFO で実行し、待機を通知する", async () => {
    const limiter = new ConcurrencyLimiter(1);
    let active = 0;
    let max = 0;
    const order = [];
    let queued = 0;
    const task = (name) => async () => {
      active += 1;
      max = Math.max(max, active);
      await sleep(20);
      order.push(name);
      active -= 1;
      return name;
    };
    const results = await Promise.all(["a", "b", "c"].map((name) => limiter.run(task(name), () => (queued += 1))));
    assert(max === 1, `max concurrency ${max}`);
    assert(order.join() === "a,b,c" && results.join() === "a,b,c", order.join());
    assert(queued === 2, `queued notifications ${queued}`);
    // A failing task releases its slot.
    await limiter.run(async () => { throw new Error("x"); }).catch(() => undefined);
    assert((await limiter.run(async () => "after")) === "after" && limiter.running === 0, "slot released after failure");
  });

  await test("PDFキャッシュ: 同一ファイルへの同時要求は1回の変換に集約、2回目以降はキャッシュ、異なるファイルは1件ずつ変換", async () => {
    plugin.clearPdfCache();
    let conversions = 0;
    let active = 0;
    let max = 0;
    const original = plugin.convertWithLibreOffice.bind(plugin);
    plugin.convertWithLibreOffice = async (...args) => {
      conversions += 1;
      active += 1;
      max = Math.max(max, active);
      try {
        return await original(...args);
      } finally {
        active -= 1;
      }
    };
    try {
      const slides = new obsidian.TFile("embed/slides.pptx");
      const book = new obsidian.TFile("embed/book.xlsx");
      let queued = 0;
      const [a, b, c, d] = await Promise.all([
        plugin.convertOfficeToPdf(slides, false, undefined, () => (queued += 1)),
        plugin.convertOfficeToPdf(slides, false),
        plugin.convertOfficeToPdf(slides, false),
        plugin.convertOfficeToPdf(book, false, undefined, () => (queued += 1))
      ]);
      assert(a === b && b === c, "same PDF path");
      assert(d !== a, "different file, different PDF");
      assert(conversions === 2, `2 conversions for 4 requests (${conversions})`);
      assert(max === 1, `conversions ran one at a time (max ${max})`);
      assert(queued === 1, `whichever file came second waited for a slot (${queued})`);
      await plugin.convertOfficeToPdf(slides, false);
      assert(conversions === 2, "cached PDF reused");
      assert(!a.startsWith(vault), "cache is outside the vault");
      assert(fs.readFileSync(a).subarray(0, 5).toString() === "%PDF-", "valid PDF");
      // Changing the engine uses a separate cache entry.
      plugin.settings.pdfEngine = "libreoffice";
      const e = await plugin.convertOfficeToPdf(slides, false);
      assert(e !== a && conversions === 3, "engine is part of the cache key");
      plugin.settings.pdfEngine = "auto";
      // Settings: cache size and clear button.
      assert((await plugin.getPdfCacheSize()) > 0, "cache size");
      const tab = plugin.settingTabs[0];
      tab.display();
      await waitFor(() => tab.containerEl.querySelector(".local-office-preview-cache-size")?.textContent.includes("KB"), 3000, "cache size shown");
      const clear = Array.from(tab.containerEl.querySelectorAll("button")).find((el) => el.textContent === "Clear cache");
      clear.click();
      await sleep(20);
      assert((await plugin.getPdfCacheSize()) === 0, "cache cleared");
      assert(tab.containerEl.textContent.includes("only available on Windows"), "engine status explains Windows-only detection");
    } finally {
      plugin.convertWithLibreOffice = original;
      plugin.settings.pdfEngine = "auto";
    }
  }, { skip: !hasSoffice });

  // --- Microsoft Office COM script (PowerShell with mocked COM objects) --------------
  const mockPrelude = (kind, scenario, logPath) => `
$global:LopeLog = '${logPath.replace(/'/g, "''")}'
$global:Scenario = '${scenario}'
$global:Kind = '${kind}'
$global:LopeMissing = '<missing>'
function global:Log([string]$m) { Add-Content -LiteralPath $global:LopeLog -Value $m -Encoding utf8 }
function global:Fmt($v) { if ($v -is [System.Reflection.Missing]) { '<missing>' } elseif ($null -eq $v) { '<null>' } else { [string]$v } }
function global:Join-Args($values) { ($values | ForEach-Object { Fmt $_ }) -join '|' }
$global:PidCalls = 0
function Get-LopeProcessIds([string]$name) {
  $global:PidCalls++
  Log "PIDS $name"
  if ($global:Scenario -eq 'shared' -or $global:Scenario -eq 'attached') { return @(100) }
  if ($global:PidCalls -eq 1) { return @(100) }
  return @(100, 4242)
}
function Test-LopeProcess([int]$id) { Log "TEST_PROCESS $id"; return ($global:Scenario -eq 'hang') }
function Stop-LopeProcess([int]$id) { Log "STOP_PROCESS $id" }
function global:State($a) {
  $parts = @("AutomationSecurity=$($a.AutomationSecurity)", "DisplayAlerts=$($a.DisplayAlerts)", "Visible=$($a.Visible)")
  if ($global:Kind -eq 'excel') { $parts += @("EnableEvents=$($a.EnableEvents)", "AskToUpdateLinks=$($a.AskToUpdateLinks)", "ScreenUpdating=$($a.ScreenUpdating)") }
  if ($global:Kind -eq 'word') { $o = $a.Options; $parts += @("UpdateLinksAtOpen=$($o.UpdateLinksAtOpen)", "UpdateFieldsAtPrint=$($o.UpdateFieldsAtPrint)", "UpdateLinksAtPrint=$($o.UpdateLinksAtPrint)") }
  $parts -join ' '
}
function Release-LopeCom($object) {
  if ($object -eq $global:MockApp) { Log ('RELEASE_APP ' + (State $global:MockApp)) } elseif ($null -ne $object) { Log 'RELEASE_DOC' }
}

$doc = [pscustomobject]@{}
$doc | Add-Member ScriptMethod ExportAsFixedFormat {
  Log ('EXPORT ' + (Join-Args $args))
  if ($global:Scenario -eq 'export-fails') { throw 'mock export failure' }
  if ($global:Scenario -eq 'slow') { Start-Sleep -Seconds 30 }
  $target = if ($global:Kind -eq 'excel') { $args[1] } else { $args[0] }
  Set-Content -LiteralPath $target -Value '%PDF-1.4 mock'
}
$doc | Add-Member ScriptMethod Close { Log ('CLOSE ' + (Join-Args $args)) }
$doc | Add-Member ScriptMethod Save { Log 'SAVE' }
$doc | Add-Member ScriptMethod SaveAs { Log ('SAVEAS ' + (Join-Args $args)) }
$global:MockDoc = $doc

$collection = [pscustomobject]@{ Count = $(if ($global:Scenario -eq 'attached') { 1 } else { 0 }) }
$collection | Add-Member ScriptMethod Open {
  Log ('OPEN ' + (Join-Args $args))
  Log ('STATE_AT_OPEN ' + (State $global:MockApp))
  return $global:MockDoc
}

$app = [pscustomobject]@{ Visible = $true; ScreenUpdating = $true; FeatureInstall = 2 }
if ($global:Kind -eq 'excel') {
  $app | Add-Member NoteProperty DisplayAlerts $true
  $app | Add-Member NoteProperty EnableEvents $true
  $app | Add-Member NoteProperty AskToUpdateLinks $true
  $app | Add-Member NoteProperty Interactive $true
  $app | Add-Member NoteProperty Workbooks $collection
} elseif ($global:Kind -eq 'word') {
  $app | Add-Member NoteProperty DisplayAlerts (-1)
  $app | Add-Member NoteProperty Options ([pscustomobject]@{ UpdateLinksAtOpen = $true; UpdateFieldsAtPrint = $true; UpdateLinksAtPrint = $true })
  $app | Add-Member NoteProperty Documents $collection
} else {
  $app | Add-Member NoteProperty DisplayAlerts 2
  $app | Add-Member NoteProperty Presentations $collection
}
if ($global:Scenario -eq 'macro') {
  $app | Add-Member ScriptProperty AutomationSecurity { 1 } { param($v) Log "AUTOSEC_IGNORED $v" }
} else {
  $app | Add-Member NoteProperty AutomationSecurity 1
}
$app | Add-Member ScriptMethod Quit { Log ('QUIT ' + (Join-Args $args)) }
$global:MockApp = $app
function New-LopeComObject([string]$progId) { Log "NEW $progId"; return $global:MockApp }
`;

  const runMock = async (kind, scenario, { timeoutMs = 60000 } = {}) => {
    const dir = fs.mkdtempSync(path.join(work, "com-"));
    const ext = kind === "excel" ? "xlsm" : kind === "word" ? "docx" : "pptx";
    const input = path.join(dir, `テスト 'quote' & (1) $x.${ext}`);
    fs.writeFileSync(input, "mock");
    const output = path.join(dir, "出力 'a'.pdf");
    const logPath = path.join(dir, "log.txt");
    const converter = new officeCom.MicrosoftOfficeConverter({
      timeoutMs,
      powershellPath: pwsh,
      platform: "win32",
      detect: async () => true,
      scriptPrelude: mockPrelude(kind, scenario, logPath)
    });
    let error = null;
    const started = Date.now();
    try {
      await converter.convert(input, output, kind);
    } catch (caught) {
      error = caught;
    }
    const log = fs.existsSync(logPath) ? fs.readFileSync(logPath, "utf8").replace(/^﻿/, "").split(/\r?\n/).filter(Boolean) : [];
    return { error, log, input, output, ms: Date.now() - started, find: (prefix) => log.find((line) => line.startsWith(prefix)) };
  };
  const pwshSkip = { skip: !pwsh };

  await test("MS Office変換(Excel, COMモック): マクロ無効化→読み取り専用で開く→PDF出力→保存せず閉じる→自分のExcelのみ終了→設定を復元", async () => {
    const r = await runMock("excel", "ok");
    assert(!r.error, r.error && r.error.message);
    assert(fs.existsSync(r.output), "PDF written");
    assert(r.find("NEW ") === "NEW Excel.Application", r.log.join("\n"));
    const open = r.find("OPEN ").slice(5).split("|");
    assert(open[0] === r.input, `input path passed intact: ${open[0]}`);
    assert(open[1] === "0", "UpdateLinks = 0 (no external link update)");
    assert(open[2] === "True", "ReadOnly = true");
    assert(open[4].startsWith("lope-no-password-"), "random password prevents a password prompt");
    assert(open[9] === "False" && open[10] === "False" && open[12] === "False", `Editable/Notify/AddToMru false: ${open.join("|")}`);
    const state = r.find("STATE_AT_OPEN ");
    assert(state.includes("AutomationSecurity=3"), `macros force-disabled before opening: ${state}`);
    assert(state.includes("DisplayAlerts=False") && state.includes("Visible=False"), state);
    assert(state.includes("EnableEvents=False") && state.includes("AskToUpdateLinks=False"), state);
    assert(r.find("EXPORT ") === `EXPORT 0|${r.output}|0|False|False|<missing>|<missing>|False`, r.find("EXPORT "));
    assert(r.find("CLOSE ") === "CLOSE False", "closed without saving");
    assert(!r.log.some((line) => line.startsWith("SAVE")), "never saved");
    assert(r.find("QUIT") !== undefined, "own instance quit");
    assert(r.find("RELEASE_APP ").includes("AutomationSecurity=1"), "AutomationSecurity restored");
    assert(r.log.indexOf(r.find("CLOSE ")) < r.log.indexOf(r.find("QUIT")), "document closed before quitting");
    assert(r.find("TEST_PROCESS ") === "TEST_PROCESS 4242" && !r.find("STOP_PROCESS"), "process exit checked, not killed");
  }, pwshSkip);

  await test("MS Office変換(Word, COMモック): 読み取り専用・非表示・リンク/フィールド更新なしで開き、オプションを元に戻す", async () => {
    const r = await runMock("word", "ok");
    assert(!r.error, r.error && r.error.message);
    const open = r.find("OPEN ").slice(5).split("|");
    assert(open[0] === r.input, open[0]);
    assert(open[1] === "False" && open[2] === "True" && open[3] === "False", `ConfirmConversions/ReadOnly/AddToRecent: ${open.join("|")}`);
    assert(open[11] === "False" && open[14] === "True", "Visible=false, NoEncodingDialog=true");
    const state = r.find("STATE_AT_OPEN ");
    assert(state.includes("AutomationSecurity=3") && state.includes("DisplayAlerts=0") && state.includes("Visible=False"), state);
    assert(state.includes("UpdateLinksAtOpen=False") && state.includes("UpdateFieldsAtPrint=False") && state.includes("UpdateLinksAtPrint=False"), state);
    assert(r.find("EXPORT ").startsWith(`EXPORT ${r.output}|17|False|`), r.find("EXPORT "));
    assert(r.find("CLOSE ") === "CLOSE 0", "wdDoNotSaveChanges");
    assert(r.find("QUIT ") === "QUIT 0", "quit without saving");
    const release = r.find("RELEASE_APP ");
    assert(release.includes("AutomationSecurity=1") && release.includes("DisplayAlerts=-1"), release);
    assert(release.includes("UpdateLinksAtOpen=True") && release.includes("UpdateFieldsAtPrint=True") && release.includes("UpdateLinksAtPrint=True"), `options restored: ${release}`);
  }, pwshSkip);

  await test("MS Office変換(PowerPoint, COMモック): ウィンドウなし読み取り専用で開き、自分で起動した場合のみ終了", async () => {
    const r = await runMock("powerpoint", "ok");
    assert(!r.error, r.error && r.error.message);
    assert(r.find("OPEN ") === `OPEN ${r.input}|-1|0|0`, r.find("OPEN "));
    assert(r.find("STATE_AT_OPEN ").includes("AutomationSecurity=3") && r.find("STATE_AT_OPEN ").includes("DisplayAlerts=1"), r.find("STATE_AT_OPEN "));
    assert(r.find("EXPORT ") === `EXPORT ${r.output}|2`, r.find("EXPORT "));
    assert(r.find("CLOSE") && r.find("QUIT"), "closed and quit");
    assert(r.find("RELEASE_APP ").includes("DisplayAlerts=2") && r.find("RELEASE_APP ").includes("AutomationSecurity=1"), r.find("RELEASE_APP "));
  }, pwshSkip);

  await test("MS Office変換(PowerPoint, COMモック): ユーザーが起動中のPowerPointは終了せず、自分のプレゼンだけ閉じて設定を戻す", async () => {
    const r = await runMock("powerpoint", "attached");
    assert(!r.error, r.error && r.error.message);
    assert(r.find("CLOSE") !== undefined, "own presentation closed");
    assert(r.find("QUIT") === undefined, "user's PowerPoint not quit");
    assert(r.find("TEST_PROCESS") === undefined && r.find("STOP_PROCESS") === undefined, "user's process untouched");
    assert(r.find("RELEASE_APP ").includes("AutomationSecurity=1") && r.find("RELEASE_APP ").includes("DisplayAlerts=2"), "settings restored");
  }, pwshSkip);

  await test("MS Office変換(COMモック): 既存のExcelインスタンスが返された場合は何も変更せず中止", async () => {
    const r = await runMock("excel", "shared");
    assert(r.error && r.error.code === "shared-instance", r.error && r.error.message);
    assert(!r.find("OPEN") && !r.find("QUIT") && !r.find("STOP_PROCESS"), r.log.join("\n"));
    assert(r.find("RELEASE_APP ").includes("AutomationSecurity=1") && r.find("RELEASE_APP ").includes("Visible=True"), "nothing changed");
  }, pwshSkip);

  await test("MS Office変換(COMモック): マクロを無効化できない場合は開かずに中止し、起動したExcelは終了", async () => {
    const r = await runMock("excel", "macro");
    assert(r.error && r.error.code === "macro", r.error && r.error.message);
    assert(!r.find("OPEN"), "document never opened");
    assert(r.find("QUIT"), "own instance quit");
  }, pwshSkip);

  await test("MS Office変換(COMモック): 出力失敗時もブックを閉じてExcelを終了し、設定を戻す", async () => {
    const r = await runMock("excel", "export-fails");
    assert(r.error && r.error.code === "failed" && r.error.message.includes("mock export failure"), r.error && r.error.message);
    assert(r.find("CLOSE ") === "CLOSE False" && r.find("QUIT"), r.log.join("\n"));
    assert(r.find("RELEASE_APP ").includes("AutomationSecurity=1"), "restored");
    assert(!fs.existsSync(r.output), "no PDF");
  }, pwshSkip);

  await test("MS Office変換(COMモック): 終了しないExcelは起動した自分のプロセスだけ強制終了", async () => {
    const r = await runMock("excel", "hang");
    assert(!r.error, r.error && r.error.message);
    assert(r.find("STOP_PROCESS ") === "STOP_PROCESS 4242", r.log.join("\n"));
  }, pwshSkip);

  await test("MS Office変換(COMモック): タイムアウトで処理を打ち切りエラーにする (Obsidianを待たせ続けない)", async () => {
    const r = await runMock("excel", "slow", { timeoutMs: 4000 });
    assert(r.error && r.error.code === "timeout", r.error && r.error.message);
    assert(r.error.message.includes("process 4242"), `started Office process terminated: ${r.error.message}`);
    assert(r.ms < 15000, `gave up quickly (${r.ms} ms)`);
  }, pwshSkip);

  await test("MS Office変換: インターネットから取得したファイル(Zone.Identifier)は保護ビューを解除せず変換しない", async () => {
    // NTFS alternate data streams do not exist here; this checks the zone parsing only.
    const dir = fs.mkdtempSync(path.join(work, "motw-"));
    const file = path.join(dir, "a.xlsx");
    fs.writeFileSync(file, "x");
    fs.writeFileSync(`${file}:Zone.Identifier`, "[ZoneTransfer]\r\nZoneId=3\r\n");
    assert((await officeCom.hasInternetZoneMark(file, "win32")) === true, "zone 3 detected");
    fs.writeFileSync(`${file}:Zone.Identifier`, "[ZoneTransfer]\r\nZoneId=2\r\n");
    assert((await officeCom.hasInternetZoneMark(file, "win32")) === false, "trusted zone allowed");
    assert((await officeCom.hasInternetZoneMark(file, "darwin")) === false, "not Windows");
    assert((await officeCom.hasInternetZoneMark(path.join(dir, "none.xlsx"), "win32")) === false, "no mark");
  });

  await test("MS Office変換: 拡張子ごとのアプリ判定とWindows以外での利用不可", async () => {
    const expected = { xlsx: "excel", xlsm: "excel", xls: "excel", docx: "word", doc: "word", pptx: "powerpoint", ppt: "powerpoint", txt: null };
    for (const [ext, kind] of Object.entries(expected)) assert(officeCom.getOfficeAppKind(`.${ext}`) === kind, ext);
    const converter = new officeCom.MicrosoftOfficeConverter({ timeoutMs: 1000, platform: "darwin" });
    assert((await converter.isAvailable("excel")) === false, "not available on macOS");
    const error = await converter.convert("/a.xlsx", "/a.pdf", "excel").catch((e) => e);
    assert(error.code === "platform", error.message);
  });

  // --- Inline previews (embeds) -------------------------------------------------------
  await test("埋め込み: 7形式(+pps/ppsx)を登録、無効化で解除、他プラグインと重複する形式はスキップ", async () => {
    for (const ext of ["xlsx", "xlsm", "xls", "docx", "doc", "pptx", "ppt", "ppsx", "pps"]) {
      assert(app.embedRegistry.isExtensionRegistered(ext), `.${ext} embed registered`);
    }
    assert(!app.embedRegistry.isExtensionRegistered("txt") && !app.embedRegistry.isExtensionRegistered("pdf"), "txt/pdf untouched");
    const otherApp = new obsidian.App(vault);
    otherApp.embedRegistry.registerExtension("xlsx", () => null); // e.g. another plugin
    const p = await loadPlugin(otherApp);
    assert(otherApp.embedRegistry.isExtensionRegistered("xlsm"), "xlsm registered despite the conflict");
    assert(logs.some((entry) => entry.level === "warn" && entry.text.includes("inline preview for .xlsx")), "conflict logged");
    p.unload();
    assert(!otherApp.embedRegistry.isExtensionRegistered("xlsm"), "unregistered on unload");
    assert(otherApp.embedRegistry.isExtensionRegistered("xlsx"), "the other plugin's embed is kept");
  });

  await test("埋め込み: 高さ指定の解釈 (#height=, |数値, 範囲制限)", async () => {
    const parse = embed.parseEmbedOptions;
    assert(parse("", null).height === null, "default");
    assert(parse("#height=640", null).height === 640, "#height");
    assert(parse("#page=3", null).page === 3, "#page");
    assert(parse("", "300").height === 300, "|300");
    assert(parse("", "800x450").height === 450, "|WxH");
    assert(parse("", "caption").height === null, "text alias ignored");
    assert(parse("", "10").height === 120, "minimum");
    assert(parse("#height=99999", null).height === 4000, "maximum");
  });

  // A fake pdf.js for jsdom (no canvas); real rendering is checked in Chromium below.
  const fakePdfJs = (pages = 3) => {
    const calls = { getDocument: [], destroyed: 0 };
    globalThis.pdfjsLib = {
      getDocument(source) {
        calls.getDocument.push(source);
        return {
          promise: Promise.resolve({
            numPages: pages,
            getPage: async () => ({
              getViewport: ({ scale }) => ({ width: 600 * scale, height: 800 * scale }),
              render: () => ({ promise: Promise.resolve(), cancel() {} })
            }),
            destroy: () => {
              calls.destroyed += 1;
            }
          })
        };
      }
    };
    return calls;
  };

  const createEmbed = (testApp, vaultPath, { alt = null, subpath = "" } = {}) => {
    const file = new obsidian.TFile(vaultPath);
    const containerEl = document.createElement("span");
    containerEl.className = "internal-embed file-embed";
    if (alt) containerEl.setAttribute("alt", alt);
    document.body.appendChild(containerEl);
    const creator = testApp.embedRegistry.getEmbedCreator(file);
    const component = creator({ app: testApp, containerEl, linktext: vaultPath, sourcePath: "embed/Embeds.md", displayMode: true }, file, subpath);
    // Same order as Obsidian: addChild (load) and then loadFile().
    component.load();
    void component.loadFile();
    return { component, containerEl, file, el: containerEl.querySelector(".local-office-embed") };
  };

  // Lets tests decide when an embed "scrolls into view".
  const installFakeIntersectionObserver = () => {
    const observers = [];
    window.IntersectionObserver = globalThis.IntersectionObserver = class {
      constructor(callback, options) {
        this.callback = callback;
        this.options = options;
        this.targets = [];
        observers.push(this);
      }
      observe(target) {
        this.targets.push(target);
      }
      unobserve() {}
      disconnect() {
        this.disconnected = true;
      }
    };
    return {
      observers,
      show(target) {
        for (const observer of observers) {
          if (!observer.disconnected && observer.targets.includes(target)) {
            observer.callback([{ target, isIntersecting: true }]);
          }
        }
      }
    };
  };

  await test("埋め込み(jsdom): 画面に入るまで変換しない遅延読み込み、変換→pdf.js表示、ツールバー操作", async () => {
    const io = installFakeIntersectionObserver();
    const pdfCalls = fakePdfJs(3);
    const original = plugin.convertOfficeToPdf.bind(plugin);
    const requested = [];
    plugin.convertOfficeToPdf = async (file, force, onSlow, onQueued) => {
      requested.push({ path: file.path, force });
      return original(file, force, onSlow, onQueued);
    };
    try {
      const { component, containerEl, el } = createEmbed(app, "embed/slides.pptx", { alt: "320" });
      assert(containerEl.classList.contains("interactive-child"), "interactive in live preview");
      assert(el.querySelector(".local-office-embed-title").textContent === "slides.pptx", "file name");
      assert(el.getAttribute("data-app") === "powerpoint" && el.querySelector(".local-office-embed-badge").textContent === "PowerPoint", "PowerPoint badge");
      for (const [ext, appType] of [["xlsx", "excel"], ["XLSM", "excel"], ["xls", "excel"], ["docx", "word"], ["doc", "word"], ["ppt", "powerpoint"], ["ppsx", "powerpoint"]]) {
        assert(embed.getEmbedAppType(ext) === appType, `${ext} -> ${appType}`);
      }
      assert(el.querySelector(".local-office-embed-body").style.height === "320px", "height from |320");
      await sleep(100);
      assert(requested.length === 0, "not converted before it is visible");
      assert(el.textContent.includes("scrolls into view"), "placeholder text");
      io.show(el);
      await waitFor(() => el.classList.contains("is-loaded") || el.classList.contains("is-error"), 150000, "embed loaded");
      assert(!el.classList.contains("is-error"), el.textContent);
      assert(requested.length === 1 && requested[0].path === "embed/slides.pptx", "converted once");
      const data = pdfCalls.getDocument[0].data;
      assert(Buffer.from(data.subarray(0, 5)).toString() === "%PDF-", "pdf.js received the converted PDF");
      assert(pdfCalls.getDocument[0].isEvalSupported === false, "pdf.js eval disabled");
      assert(el.querySelectorAll(".local-office-embed-page").length === 3, "page placeholders");
      assert(el.querySelector(".local-office-embed-page-count").textContent === "/ 3", "page count");
      const btn = (label) => Array.from(el.querySelectorAll("button")).find((b) => b.getAttribute("aria-label") === label);
      btn("Next page").click();
      assert(el.getAttribute("data-current-page") === "2", "next page");
      btn("Next page").click();
      btn("Next page").click();
      assert(el.getAttribute("data-current-page") === "3", "clamped at last page");
      const input = el.querySelector(".local-office-embed-page-input");
      input.value = "1";
      input.dispatchEvent(new dom.window.Event("change"));
      assert(el.getAttribute("data-current-page") === "1", "page input");
      btn("Zoom in").click();
      assert(el.getAttribute("data-zoom") !== "fit", "zoomed");
      btn("Fit width").click();
      assert(el.getAttribute("data-zoom") === "fit", "fit width");
      btn("Collapse").click();
      assert(el.classList.contains("is-collapsed") && el.querySelector(".local-office-embed-body").style.display === "none", "collapsed");
      btn("Expand").click();
      assert(!el.classList.contains("is-collapsed"), "expanded");
      btn("Open in Obsidian (Ctrl/Cmd+click: new tab)").click();
      assert(app.openedFiles.at(-1).path === "embed/slides.pptx", "open in Obsidian");
      // Clicks do not bubble to the editor (live preview would otherwise select the link).
      let bubbled = false;
      containerEl.addEventListener("click", () => (bubbled = true));
      btn("Next page").click();
      assert(!bubbled, "click handled inside the embed");
      // Unloading releases pdf.js and observers.
      component.unload();
      assert(pdfCalls.destroyed === 1, "pdf document destroyed");
      containerEl.remove();
    } finally {
      plugin.convertOfficeToPdf = original;
      delete window.IntersectionObserver;
      delete globalThis.IntersectionObserver;
    }
  }, { skip: !hasSoffice });

  await test("埋め込み(jsdom): OneDrive取得待ち・変換待ちの表示、失敗時のエラー表示と再試行", async () => {
    fakePdfJs(1);
    const original = plugin.convertOfficeToPdf.bind(plugin);
    let release;
    let attempts = 0;
    plugin.convertOfficeToPdf = async (file, force, onSlow, onQueued) => {
      attempts += 1;
      if (attempts === 1) {
        onQueued();
        await sleep(30);
        onSlow();
        await new Promise((resolve) => (release = resolve));
        throw Object.assign(new Error("Reading the file did not finish within 120 seconds."), { hint: "The file may still be downloading from OneDrive." });
      }
      return original(file, force, onSlow, onQueued);
    };
    try {
      const { component, containerEl, el } = createEmbed(app, "embed/book.xlsx");
      assert(el.querySelector(".local-office-embed-body").style.height === "500px", "default height from settings");
      await waitFor(() => el.textContent.includes("Waiting for other conversions"), 3000, "queued status");
      await waitFor(() => el.textContent.includes("Waiting for the file to download"), 3000, "download status");
      release();
      await waitFor(() => el.classList.contains("is-error"), 3000, "error");
      assert(el.textContent.includes("Could not show the inline preview."), el.textContent);
      assert(el.textContent.includes("did not finish within 120 seconds") && el.textContent.includes("downloading from OneDrive"), "cause and remedy");
      Array.from(el.querySelectorAll("button")).find((b) => b.textContent === "Retry").click();
      await waitFor(() => el.classList.contains("is-loaded") || (attempts > 1 && el.classList.contains("is-error") && !el.textContent.includes("120 seconds")), 150000, "retry");
      assert(el.classList.contains("is-loaded"), el.textContent);
      assert(attempts === 2, "retried once");
      component.unload();
      containerEl.remove();
    } finally {
      plugin.convertOfficeToPdf = original;
    }
  }, { skip: !hasSoffice });

  await test("埋め込み(jsdom): 日本語表示", async () => {
    fakePdfJs(1);
    const original = plugin.convertOfficeToPdf.bind(plugin);
    plugin.convertOfficeToPdf = async () => {
      throw new Error("boom");
    };
    const previous = plugin.settings.language;
    try {
      plugin.settings.language = "ja";
      LOPE.setLanguage("ja");
      const { component, containerEl, el } = createEmbed(app, "embed/book.xlsx");
      await waitFor(() => el.classList.contains("is-error"), 3000, "error");
      assert(el.textContent.includes("埋め込みプレビューを表示できませんでした。"), el.textContent);
      const labels = Array.from(el.querySelectorAll("button")).map((b) => b.getAttribute("aria-label"));
      for (const label of ["折りたたむ", "前のページ", "次のページ", "拡大", "縮小", "幅に合わせる", "既定のアプリで開く", "再試行"]) {
        assert(labels.includes(label), `${label} in ${labels.join(",")}`);
      }
      component.unload();
      containerEl.remove();
    } finally {
      plugin.convertOfficeToPdf = original;
      plugin.settings.language = previous;
      LOPE.setLanguage(previous);
    }
  });

  // --- "Open" buttons on Obsidian's PDF embeds and opening without confirmation ---------
  // Same DOM as Obsidian's PDF embed: .internal-embed.pdf-embed > .pdf-toolbar > .pdf-toolbar-right
  const createPdfEmbed = (testApp, src, notePath) => {
    const leaf = new obsidian.WorkspaceLeaf(testApp);
    const containerEl = document.createElement("div");
    leaf.view = { containerEl, file: new obsidian.TFile(notePath), getViewType: () => "markdown" };
    testApp.openLeaves.push(leaf);
    document.body.appendChild(containerEl);
    const embedEl = containerEl.createEl("span", { cls: "internal-embed pdf-embed is-loaded" });
    embedEl.setAttribute("src", src);
    const toolbar = embedEl.createDiv({ cls: "pdf-toolbar" });
    toolbar.createDiv({ cls: "pdf-toolbar-left" });
    const right = toolbar.createDiv({ cls: "pdf-toolbar-right" });
    const close = () => {
      containerEl.remove();
      testApp.openLeaves.splice(testApp.openLeaves.indexOf(leaf), 1);
    };
    return { embedEl, right, close };
  };

  await test("PDF埋め込み: ツールバーの「…」の左に「Obsidianで開く」「既定のアプリで開く」ボタンを追加", async () => {
    const { embedEl, right, close } = createPdfEmbed(app, "マニュアル 1.pdf#page=2", "embed/Embeds.md");
    try {
      const actions = await waitFor(() => right.querySelector(".local-office-pdf-embed-actions"), 3000, "buttons added");
      // Obsidian adds its spacer and "more" button once the viewer is ready.
      right.createDiv({ cls: "pdf-toolbar-spacer" });
      const more = right.createDiv({ cls: "clickable-icon" });
      more.setAttribute("aria-label", "More options");
      await waitFor(() => right.children[1] === actions, 3000, "buttons placed after the spacer");
      assert(right.lastElementChild === more, "more button stays at the right end");
      assert(right.querySelectorAll(".local-office-pdf-embed-actions").length === 1, "added once");
      const open = actions.querySelector(".local-office-pdf-open");
      const external = actions.querySelector(".local-office-pdf-open-external");
      assert(open.getAttribute("aria-label") === "Open in Obsidian (Ctrl/Cmd+click: new tab)" && open.classList.contains("clickable-icon"), "open button");
      assert(external.getAttribute("aria-label") === "Open in default app" && external.querySelector("svg"), "icon button");
      let bubbled = false;
      embedEl.addEventListener("click", () => (bubbled = true));
      open.click();
      assert(app.openedFiles.at(-1).path === "embed/マニュアル 1.pdf" && app.openedFiles.at(-1).newLeaf === false, JSON.stringify(app.openedFiles.at(-1)));
      assert(app.metadataCache.resolveCalls.at(-1).sourcePath === "embed/Embeds.md" && app.metadataCache.resolveCalls.at(-1).linkpath === "マニュアル 1.pdf", "resolved relative to the note, subpath removed");
      open.dispatchEvent(new dom.window.MouseEvent("click", { ctrlKey: true, bubbles: true }));
      assert(app.openedFiles.at(-1).newLeaf === "tab", "Ctrl+click opens a new tab");
      shellCalls.length = 0;
      external.click();
      await sleep(10);
      assert(shellCalls[0] === path.join(vault, "embed", "マニュアル 1.pdf"), `opened directly: ${shellCalls[0]}`);
      assert(!bubbled, "clicks do not reach the editor");
      // Turning the setting off removes the buttons; on adds them again.
      const tab = plugin.settingTabs[0];
      tab.display();
      const toggle = tab.containerEl.querySelector("input.checkbox-toggle");
      assert(toggle && toggle.checked, "enabled by default");
      toggle.checked = false;
      toggle.dispatchEvent(new dom.window.Event("change"));
      await waitFor(() => !right.querySelector(".local-office-pdf-embed-actions"), 3000, "removed when disabled");
      assert(plugin._data.pdfEmbedButtons === false, "saved");
      toggle.checked = true;
      toggle.dispatchEvent(new dom.window.Event("change"));
      await waitFor(() => right.querySelector(".local-office-pdf-embed-actions"), 3000, "added again");
    } finally {
      close();
    }
  });

  await test("既定のアプリで開く: Obsidianの確認ダイアログを出さずに直接開き、失敗時は通知、shellが無い場合は従来の方法", async () => {
    const file = new obsidian.TFile("embed/book.xlsx");
    let obsidianCalls = 0;
    app.openWithDefaultApp = () => (obsidianCalls += 1);
    const original = globalThis.__lopeElectronShell;
    try {
      shellCalls.length = 0;
      await plugin.openWithDefaultApp(file);
      assert(shellCalls[0] === path.join(vault, "embed", "book.xlsx") && obsidianCalls === 0, "shell.openPath used (no confirmation)");
      globalThis.__lopeElectronShell = { openPath: async () => "No application is associated" };
      await plugin.openWithDefaultApp(file);
      assert(obsidian.notices.at(-1).includes("No application is associated"), obsidian.notices.at(-1));
      globalThis.__lopeElectronShell = null;
      await plugin.openWithDefaultApp(file); // require("electron") fails in tests
      assert(obsidianCalls === 1, "fallback to Obsidian's openWithDefaultApp");
    } finally {
      globalThis.__lopeElectronShell = original;
      delete app.openWithDefaultApp;
    }
  });

  // --- Real pdf.js rendering in Chromium -------------------------------------------
  await test("埋め込み(Chromium + pdf.js): 遅延読み込み、表示ページだけ描画、ページ移動・拡大縮小・折りたたみ", async () => {
    const pdfPath = await plugin.convertOfficeToPdf(new obsidian.TFile("embed/slides.pptx"), false);
    const pdfjsDir = path.join(path.dirname(require.resolve("pdfjs-dist/package.json")), "build");
    const result = await ctx.withChromium(async (page, bundle) => {
      await page.route("http://lope.test/**", (route) => {
        const rel = decodeURIComponent(new URL(route.request().url()).pathname.slice(1));
        if (rel === "") return route.fulfill({ contentType: "text/html", body: "<!doctype html><body style='margin:0'></body>" });
        if (rel === "plugin.js") return route.fulfill({ contentType: "text/javascript", body: fs.readFileSync(bundle) });
        if (rel.startsWith("pdfjs/")) return route.fulfill({ contentType: "text/javascript", body: fs.readFileSync(path.join(pdfjsDir, rel.slice(6))) });
        if (rel === "doc.pdf") return route.fulfill({ contentType: "application/pdf", body: fs.readFileSync(pdfPath) });
        return route.fulfill({ status: 404, body: "" });
      });
      await page.setViewportSize({ width: 900, height: 700 });
      await page.goto("http://lope.test/");
      await page.addScriptTag({ url: "http://lope.test/plugin.js" });
      // Obsidian loads the plugin's styles.css.
      await page.addStyleTag({ content: fs.readFileSync(path.join(here, "..", "styles.css"), "utf8") });
      await page.addScriptTag({
        type: "module",
        content: "import * as p from '/pdfjs/pdf.min.mjs'; p.GlobalWorkerOptions.workerSrc = '/pdfjs/pdf.worker.min.mjs'; window.pdfjsLib = p; window.pdfReady = true;"
      });
      await page.waitForFunction(() => window.pdfReady === true);
      return page.evaluate(async () => {
        const { embed, obsidian } = window.LOPE;
        obsidian.installDomHelpers(window);
        const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
        const waitFor = async (fn, ms, label) => {
          const start = performance.now();
          while (!fn()) {
            if (performance.now() - start > ms) throw new Error(`timeout: ${label}`);
            await sleep(25);
          }
        };
        const app = new obsidian.App("/vault");
        const owner = new obsidian.Component();
        const conversions = [];
        embed.registerOfficeEmbeds(owner, {
          app,
          extensions: embed.EMBED_EXTENSIONS,
          getEmbedHeight: () => 420,
          convertToPdf: async (file) => {
            conversions.push(file.path);
            return "/doc.pdf";
          },
          readPdf: async (url) => new Uint8Array(await (await fetch(url)).arrayBuffer()),
          openFile: () => {},
          openWithDefaultApp: () => {}
        });
        const spacer = document.body.createDiv();
        spacer.style.height = "3000px";
        const containerEl = document.body.createEl("span", { cls: "internal-embed" });
        containerEl.style.display = "block";
        containerEl.style.width = "800px";
        const file = new obsidian.TFile("embed/slides.pptx");
        const component = app.embedRegistry.getEmbedCreator(file)({ app, containerEl, linktext: file.path, sourcePath: "a.md" }, file, "");
        component.load();
        await component.loadFile();
        await sleep(400);
        const before = conversions.length;
        containerEl.scrollIntoView();
        const root = containerEl.querySelector(".local-office-embed");
        await waitFor(() => root.querySelector(".local-office-embed-page.is-rendered") || root.classList.contains("is-error"), 20000, "first page");
        if (root.classList.contains("is-error")) return { error: root.textContent };
        const pagesEl = root.querySelector(".local-office-embed-pages");
        const rendered = () => Array.from(root.querySelectorAll(".local-office-embed-page.is-rendered")).map((el) => Number(el.dataset.page));
        const firstCanvas = root.querySelector("canvas");
        const ctx2d = firstCanvas.getContext("2d");
        const pixels = ctx2d.getImageData(0, 0, firstCanvas.width, firstCanvas.height).data;
        let ink = 0;
        for (let i = 0; i < pixels.length; i += 4) if (pixels[i] < 128 && pixels[i + 3] > 0) ink += 1;
        const renderedInitially = rendered();
        const btn = (label) => Array.from(root.querySelectorAll("button")).find((b) => b.getAttribute("aria-label") === label);
        btn("Next page").click();
        await sleep(300);
        const afterNext = { page: root.dataset.currentPage, scrollTop: pagesEl.scrollTop, input: root.querySelector(".local-office-embed-page-input").value };
        const input = root.querySelector(".local-office-embed-page-input");
        input.value = "5";
        input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
        await waitFor(() => rendered().includes(5), 10000, "page 5");
        await sleep(300);
        const afterJump = { page: root.dataset.currentPage, rendered: rendered() };
        // Scrolling inside the embed updates the page number.
        pagesEl.scrollTop = root.querySelector('[data-page="3"]').offsetTop;
        await sleep(300);
        const afterScroll = root.dataset.currentPage;
        const widthBefore = root.querySelector('[data-page="3"]').getBoundingClientRect().width;
        btn("Zoom in").click();
        await sleep(300);
        const zoomLabel = root.querySelector(".local-office-embed-zoom-label").textContent;
        const widthZoomed = root.querySelector('[data-page="3"]').getBoundingClientRect().width;
        btn("Zoom out").click();
        btn("Zoom out").click();
        await sleep(300);
        const widthOut = root.querySelector('[data-page="3"]').getBoundingClientRect().width;
        btn("Fit width").click();
        await sleep(300);
        const widthFit = root.querySelector('[data-page="3"]').getBoundingClientRect().width;
        btn("Collapse").click();
        const collapsedHeight = root.getBoundingClientRect().height;
        btn("Expand").click();
        await sleep(100);
        const bodyHeight = root.querySelector(".local-office-embed-body").getBoundingClientRect().height;
        const pageScrollY = window.scrollY;
        const pageCount = root.querySelectorAll(".local-office-embed-page").length;
        const accent = getComputedStyle(root).borderLeftColor;
        const badgeColor = getComputedStyle(root.querySelector(".local-office-embed-badge")).backgroundColor;
        btn("Previous page").click();
        await sleep(400);
        window.__lopeComponent = component;
        return {
          before,
          conversions: conversions.length,
          pages: pageCount,
          accent,
          badgeColor,
          renderedInitially,
          ink,
          afterNext,
          afterJump,
          afterScroll,
          widthBefore,
          widthZoomed,
          widthOut,
          widthFit,
          zoomLabel,
          collapsedHeight,
          bodyHeight,
          pageScrollY
        };
      }).then(async (value) => {
        if (process.env.LOPE_SCREENSHOT) {
          await page.locator(".local-office-embed").screenshot({ path: process.env.LOPE_SCREENSHOT });
        }
        await page.evaluate(() => window.__lopeComponent.unload());
        return value;
      });
    });
    assert(!result.error, result.error);
    assert(result.before === 0, "not converted while off-screen");
    assert(result.accent === "rgb(196, 62, 28)" && result.badgeColor === "rgb(196, 62, 28)", `PowerPoint colour ${result.accent} / ${result.badgeColor}`);
    assert(result.conversions === 1, `converted once (${result.conversions})`);
    assert(result.ink > 100, `page 1 actually drawn (${result.ink} dark pixels)`);
    assert(result.renderedInitially.length < result.pages, `only visible pages rendered: ${result.renderedInitially} of ${result.pages}`);
    assert(result.afterNext.page === "2" && result.afterNext.input === "2" && result.afterNext.scrollTop > 0, JSON.stringify(result.afterNext));
    assert(result.afterJump.page === "5" && !result.afterJump.rendered.includes(1), `page 1 released after jumping: ${JSON.stringify(result.afterJump)}`);
    assert(result.afterScroll === "3", `scroll tracks page (${result.afterScroll})`);
    assert(result.widthZoomed > result.widthBefore && result.widthOut < result.widthZoomed, `zoom ${result.widthBefore} -> ${result.widthZoomed} -> ${result.widthOut}`);
    assert(Math.abs(result.widthFit - result.widthBefore) < 2, "fit width restored");
    assert(/^\d+%$/.test(result.zoomLabel), result.zoomLabel);
    assert(result.collapsedHeight < 60, `collapsed height ${result.collapsedHeight}`);
    assert(Math.abs(result.bodyHeight - 420) < 2, `body height ${result.bodyHeight}`);
    console.log(`      Chromium embed: ${result.pages} pages, rendered initially ${result.renderedInitially.join(",")}`);
  }, { skip: !hasSoffice });
}
