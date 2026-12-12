// Microsoft Office (Excel / Word / PowerPoint) PDF export through COM automation on Windows.
//
// Kept independent from the rest of the plugin (no Obsidian imports) so it can be maintained
// separately from the original "Local Office Preview" code base.
//
// Safety rules implemented here:
// - Only a temporary copy of the document is opened, always read-only; nothing is saved.
// - VBA macros are force-disabled (AutomationSecurity = msoAutomationSecurityForceDisable)
//   before any document is opened. If that cannot be guaranteed, the conversion is refused.
// - External links / data connections are not updated (UpdateLinks = 0, Word link options off).
// - Protected View is never bypassed: files carrying an Internet / Restricted zone mark
//   (Mark of the Web) are refused, because the temporary copy would lose that mark.
// - Application windows and dialogs are hidden (Visible = false, DisplayAlerts off).
// - Office instances started by the conversion are quit and, if they do not exit, the exact
//   process that was started is terminated. Instances the user already had open are never
//   quit (PowerPoint attaches to a running instance; only our presentation is closed and the
//   changed settings are restored).
import * as childProcess from "child_process";
import * as fs from "fs";

export type OfficeAppKind = "excel" | "word" | "powerpoint";

export type OfficeConversionErrorCode =
  | "platform"
  | "unavailable"
  | "protected-view"
  | "macro"
  | "shared-instance"
  | "timeout"
  | "failed";

export class OfficeConversionError extends Error {
  code: OfficeConversionErrorCode;
  app: OfficeAppKind | null;

  constructor(code: OfficeConversionErrorCode, message: string, app: OfficeAppKind | null = null) {
    super(message);
    this.name = "OfficeConversionError";
    this.code = code;
    this.app = app;
  }
}

const PROG_IDS: Record<OfficeAppKind, string> = {
  excel: "Excel.Application",
  word: "Word.Application",
  powerpoint: "PowerPoint.Application"
};

const PROCESS_NAMES: Record<OfficeAppKind, string> = {
  excel: "EXCEL",
  word: "WINWORD",
  powerpoint: "POWERPNT"
};

const KIND_BY_EXTENSION: Record<string, OfficeAppKind> = {
  xls: "excel",
  xlsx: "excel",
  xlsm: "excel",
  doc: "word",
  docx: "word",
  ppt: "powerpoint",
  pptx: "powerpoint",
  pps: "powerpoint",
  ppsx: "powerpoint"
};

export function getOfficeAppKind(extension: string): OfficeAppKind | null {
  return KIND_BY_EXTENSION[extension.replace(/^\./, "").toLowerCase()] ?? null;
}

export function getOfficeAppLabel(kind: OfficeAppKind): string {
  return kind === "excel" ? "Excel" : kind === "word" ? "Word" : "PowerPoint";
}

export interface MicrosoftOfficeConverterOptions {
  timeoutMs: number;
  /** For tests only: PowerShell executable (defaults to powershell.exe). */
  powershellPath?: string;
  /** For tests only: script prepended to the export script (e.g. COM mocks). */
  scriptPrelude?: string;
  /** For tests only: platform override. */
  platform?: NodeJS.Platform;
  /** For tests only: availability check override. */
  detect?: (kind: OfficeAppKind) => Promise<boolean>;
}

export class MicrosoftOfficeConverter {
  private detection = new Map<OfficeAppKind, Promise<boolean>>();

  constructor(private options: MicrosoftOfficeConverterOptions) {}

  isSupportedPlatform(): boolean {
    return (this.options.platform ?? process.platform) === "win32";
  }

  /** Detects whether the Office application is registered for COM automation (cached). */
  isAvailable(kind: OfficeAppKind): Promise<boolean> {
    if (!this.isSupportedPlatform()) return Promise.resolve(false);
    let pending = this.detection.get(kind);
    if (!pending) {
      pending = this.options.detect ? this.options.detect(kind) : detectComRegistration(PROG_IDS[kind]);
      this.detection.set(kind, pending);
    }
    return pending;
  }

  /** Forgets cached detection results (e.g. after Office was installed). */
  resetDetection() {
    this.detection.clear();
  }

  async convert(inputPath: string, outputPath: string, kind: OfficeAppKind): Promise<void> {
    const label = getOfficeAppLabel(kind);
    if (!this.isSupportedPlatform()) {
      throw new OfficeConversionError("platform", "Microsoft Office conversion is only available on Windows.", kind);
    }
    if (!(await this.isAvailable(kind))) {
      throw new OfficeConversionError("unavailable", `Microsoft ${label} is not installed or not registered for automation.`, kind);
    }
    const script = `${this.options.scriptPrelude ?? ""}\n${buildOfficeExportScript(kind, inputPath, outputPath)}`;
    const result = await runPowerShell(script, this.options.timeoutMs, this.options.powershellPath ?? "powershell.exe");
    if (result.timedOut) {
      throw new OfficeConversionError(
        "timeout",
        `Microsoft ${label} did not finish the PDF export within ${Math.round(this.options.timeoutMs / 1000)} seconds${result.killedPid ? ` (process ${result.killedPid} was terminated)` : ""}.`,
        kind
      );
    }
    const errorLine = result.lines.find((line) => line.startsWith("LOPE_ERROR="));
    if (errorLine || result.exitCode !== 0 || !result.lines.includes("LOPE_OK")) {
      const detail = errorLine ? errorLine.slice("LOPE_ERROR=".length) : (result.stderr.trim() || `exit code ${result.exitCode}`);
      if (detail.startsWith("LOPE_MACRO")) throw new OfficeConversionError("macro", `Microsoft ${label}: ${detail}`, kind);
      if (detail.startsWith("LOPE_SHARED")) throw new OfficeConversionError("shared-instance", `Microsoft ${label}: ${detail}`, kind);
      throw new OfficeConversionError("failed", `Microsoft ${label}: ${detail}`, kind);
    }
    if (!fs.existsSync(outputPath)) {
      throw new OfficeConversionError("failed", `Microsoft ${label} finished without producing a PDF.`, kind);
    }
  }
}

/**
 * True when the file carries a Mark of the Web for the Internet (3) or Restricted (4) zone.
 * Office would open such files in Protected View; the plugin respects that and does not
 * convert them with Office.
 */
export async function hasInternetZoneMark(filePath: string, platform: NodeJS.Platform = process.platform): Promise<boolean> {
  if (platform !== "win32") return false;
  try {
    const zone = await fs.promises.readFile(`${filePath}:Zone.Identifier`, "utf8");
    const match = /ZoneId\s*=\s*(\d+)/i.exec(zone);
    return Boolean(match && Number.parseInt(match[1], 10) >= 3);
  } catch {
    return false;
  }
}

function detectComRegistration(progId: string): Promise<boolean> {
  return new Promise((resolve) => {
    childProcess.execFile(
      "reg",
      ["query", `HKCR\\${progId}\\CLSID`],
      { windowsHide: true, timeout: 10000 },
      (error) => resolve(!error)
    );
  });
}

interface PowerShellResult {
  exitCode: number | null;
  lines: string[];
  stderr: string;
  timedOut: boolean;
  killedPid: number | null;
}

function runPowerShell(script: string, timeoutMs: number, executable: string): Promise<PowerShellResult> {
  return new Promise((resolve, reject) => {
    const encoded = Buffer.from(script, "utf16le").toString("base64");
    let child: childProcess.ChildProcess;
    try {
      child = childProcess.spawn(
        executable,
        ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        { windowsHide: true, stdio: ["ignore", "pipe", "pipe"] }
      );
    } catch (error) {
      reject(error);
      return;
    }
    let stdout = "";
    let stderr = "";
    let ownPid: number | null = null;
    let timedOut = false;
    let killedPid: number | null = null;
    let settled = false;

    child.stdout?.on("data", (chunk: Buffer) => {
      stdout += chunk.toString("utf8");
      const match = /LOPE_PID=(\d+)/.exec(stdout);
      if (match) ownPid = Number.parseInt(match[1], 10);
    });
    child.stderr?.on("data", (chunk: Buffer) => {
      stderr += chunk.toString("utf8");
    });

    const timer = setTimeout(() => {
      timedOut = true;
      try {
        child.kill();
      } catch {
        // already gone
      }
      // The Office process was started by COM (not as a child of PowerShell), so it is
      // terminated by its own process id. Only the instance this conversion started is
      // ever terminated.
      if (ownPid) {
        killedPid = ownPid;
        childProcess.execFile("taskkill", ["/PID", String(ownPid), "/T", "/F"], { windowsHide: true }, () => undefined);
      }
    }, timeoutMs);

    const finish = (exitCode: number | null) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve({
        exitCode,
        lines: stdout.split(/\r?\n/).map((line) => line.trim()).filter(Boolean),
        stderr,
        timedOut,
        killedPid
      });
    };
    child.on("error", (error) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      reject(error);
    });
    child.on("close", (code) => finish(code));
  });
}

function psString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

/** Builds the PowerShell export script. Exported for tests. */
export function buildOfficeExportScript(kind: OfficeAppKind, inputPath: string, outputPath: string): string {
  const parts = KIND_SCRIPTS[kind];
  return `
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
if (-not (Test-Path function:New-LopeComObject)) { function New-LopeComObject([string]$progId) { New-Object -ComObject $progId } }
if (-not (Test-Path function:Get-LopeProcessIds)) { function Get-LopeProcessIds([string]$name) { @(Get-Process -Name $name -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }) } }
if (-not (Test-Path function:Test-LopeProcess)) { function Test-LopeProcess([int]$id) { [bool](Get-Process -Id $id -ErrorAction SilentlyContinue) } }
if (-not (Test-Path function:Stop-LopeProcess)) { function Stop-LopeProcess([int]$id) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue } }
if (-not (Test-Path function:Release-LopeCom)) { function Release-LopeCom($object) { if ($null -ne $object) { try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) } catch {} } } }

$inputPath = ${psString(inputPath)}
$outputPath = ${psString(outputPath)}
$kind = '${kind}'
# Omitted COM argument. Tests replace it, because PowerShell script mocks cannot receive Missing.Value.
$missing = if (Test-Path variable:global:LopeMissing) { $global:LopeMissing } else { [System.Reflection.Missing]::Value }
# A random password: password-protected files then fail to open instead of showing a prompt.
$noPassword = 'lope-no-password-' + [guid]::NewGuid().ToString('N')
$app = $null
$doc = $null
$ownsApp = $false
$ownPid = 0
$saved = @{}
$exitCode = 0
try {
  $before = @(Get-LopeProcessIds '${PROCESS_NAMES[kind]}')
  $app = New-LopeComObject '${PROG_IDS[kind]}'
  $after = @(Get-LopeProcessIds '${PROCESS_NAMES[kind]}')
  $newIds = @($after | Where-Object { $before -notcontains $_ })
  if ($newIds.Count -ge 1) { $ownsApp = $true }
  if ($newIds.Count -eq 1) { $ownPid = [int]$newIds[0]; Write-Output "LOPE_PID=$ownPid" }
  if (-not $ownsApp -and $kind -ne 'powerpoint') {
    throw 'LOPE_SHARED: Office returned an instance that was already running; the conversion was skipped so that it is not affected.'
  }

  # Never show "install this feature" prompts.
  if ($ownsApp) { try { $app.FeatureInstall = 0 } catch {} }
  # Force-disable macros before opening anything.
  $saved['AutomationSecurity'] = $app.AutomationSecurity
  $app.AutomationSecurity = 3
  if ($app.AutomationSecurity -ne 3) { throw 'LOPE_MACRO: macros could not be force-disabled.' }
${parts.body}
  if (-not (Test-Path -LiteralPath $outputPath)) { throw 'Office finished without producing a PDF.' }
  Write-Output 'LOPE_OK'
} catch {
  $exitCode = 2
  Write-Output ('LOPE_ERROR=' + ($_.Exception.Message -replace '[\\r\\n]+', ' '))
} finally {
  if ($null -ne $doc) {
    try { ${parts.close} } catch {}
    Release-LopeCom $doc
    $doc = $null
  }
  if ($null -ne $app) {
${parts.restore}
    if ($saved.ContainsKey('AutomationSecurity')) { try { $app.AutomationSecurity = $saved['AutomationSecurity'] } catch {} }
    if ($ownsApp) { try { ${parts.quit} } catch {} }
    Release-LopeCom $app
    $app = $null
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  [GC]::Collect()
  if ($ownsApp -and $ownPid -gt 0) {
    for ($i = 0; $i -lt 20 -and (Test-LopeProcess $ownPid); $i++) { Start-Sleep -Milliseconds 250 }
    if (Test-LopeProcess $ownPid) { Stop-LopeProcess $ownPid; Write-Output "LOPE_KILLED=$ownPid" }
  }
}
exit $exitCode
`;
}

const KIND_SCRIPTS: Record<OfficeAppKind, { body: string; close: string; restore: string; quit: string }> = {
  excel: {
    body: `
  $app.Visible = $false
  $app.DisplayAlerts = $false
  $app.ScreenUpdating = $false
  $app.EnableEvents = $false
  $app.AskToUpdateLinks = $false
  try { $app.Interactive = $false } catch {}
  # Workbooks.Open(FileName, UpdateLinks=0, ReadOnly=true, Format, Password, WriteResPassword,
  #   IgnoreReadOnlyRecommended=true, Origin, Delimiter, Editable=false, Notify=false, Converter, AddToMru=false)
  $doc = $app.Workbooks.Open($inputPath, 0, $true, $missing, $noPassword, $missing, $true, $missing, $missing, $false, $false, $missing, $false)
  # ExportAsFixedFormat(Type=xlTypePDF, Filename, Quality=standard, IncludeDocProperties=false,
  #   IgnorePrintAreas=false, From, To, OpenAfterPublish=false)
  $doc.ExportAsFixedFormat(0, $outputPath, 0, $false, $false, $missing, $missing, $false)`,
    close: "$doc.Close($false)",
    restore: "",
    quit: "$app.Quit()"
  },
  word: {
    body: `
  $app.Visible = $false
  $app.ScreenUpdating = $false
  $saved['DisplayAlerts'] = $app.DisplayAlerts
  $app.DisplayAlerts = 0
  # Word keeps these options per user; they are restored afterwards.
  $options = $app.Options
  $saved['UpdateLinksAtOpen'] = $options.UpdateLinksAtOpen
  $options.UpdateLinksAtOpen = $false
  $saved['UpdateFieldsAtPrint'] = $options.UpdateFieldsAtPrint
  $options.UpdateFieldsAtPrint = $false
  $saved['UpdateLinksAtPrint'] = $options.UpdateLinksAtPrint
  $options.UpdateLinksAtPrint = $false
  # Documents.Open(FileName, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false,
  #   PasswordDocument, PasswordTemplate, Revert=false, WritePasswordDocument, WritePasswordTemplate,
  #   Format, Encoding, Visible=false, OpenAndRepair=false, DocumentDirection, NoEncodingDialog=true)
  $doc = $app.Documents.Open($inputPath, $false, $true, $false, $noPassword, $noPassword, $false, $missing, $missing, $missing, $missing, $false, $false, $missing, $true)
  # ExportAsFixedFormat(OutputFileName, wdExportFormatPDF=17, OpenAfterExport=false, OptimizeFor=print,
  #   Range=all, From, To, Item=content, IncludeDocProps=false, KeepIRM=true, CreateBookmarks=none,
  #   DocStructureTags=true, BitmapMissingFonts=true, UseISO19005_1=false)
  $doc.ExportAsFixedFormat($outputPath, 17, $false, 0, 0, 1, 1, 0, $false, $true, 0, $true, $true, $false)`,
    close: "$doc.Close(0)",
    restore: `
    $wordOptions = $null
    try { $wordOptions = $app.Options } catch {}
    if ($null -ne $wordOptions) {
      foreach ($name in @('UpdateLinksAtOpen', 'UpdateFieldsAtPrint', 'UpdateLinksAtPrint')) {
        if ($saved.ContainsKey($name)) { try { $wordOptions.$name = $saved[$name] } catch {} }
      }
    }
    if ($saved.ContainsKey('DisplayAlerts')) { try { $app.DisplayAlerts = $saved['DisplayAlerts'] } catch {} }`,
    quit: "$app.Quit(0)"
  },
  powerpoint: {
    body: `
  $saved['DisplayAlerts'] = $app.DisplayAlerts
  $app.DisplayAlerts = 1
  # Presentations.Open(FileName, ReadOnly=msoTrue, Untitled=msoFalse, WithWindow=msoFalse)
  $doc = $app.Presentations.Open($inputPath, -1, 0, 0)
  try {
    # ExportAsFixedFormat(Path, ppFixedFormatTypePDF=2)
    $doc.ExportAsFixedFormat($outputPath, 2)
  } catch {
    # Some PowerShell/Office combinations reject the optional arguments; SaveAs(ppSaveAsPDF=32)
    # writes the same PDF from the read-only temporary copy.
    $doc.SaveAs($outputPath, 32)
  }`,
    close: "$doc.Close()",
    restore: `
    if ($saved.ContainsKey('DisplayAlerts')) { try { $app.DisplayAlerts = $saved['DisplayAlerts'] } catch {} }`,
    // Quit only when no other presentation is open in the instance this conversion started.
    quit: "if ($app.Presentations.Count -eq 0) { $app.Quit() }"
  }
};
