param(
  [Parameter(Mandatory = $true)]
  [string]$VaultPath
)

$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $PSScriptRoot
$pluginDir = Join-Path $VaultPath ".obsidian\plugins\local-office-preview-enhanced"

$requiredFiles = @(
  "main.js",
  "manifest.json",
  "styles.css"
)

foreach ($file in $requiredFiles) {
  $source = Join-Path $projectRoot $file
  if (-not (Test-Path $source)) {
    throw "Missing required file: $source. Run npm run build first."
  }
}

New-Item -ItemType Directory -Force -Path $pluginDir | Out-Null

foreach ($file in $requiredFiles) {
  Copy-Item -Path (Join-Path $projectRoot $file) -Destination (Join-Path $pluginDir $file) -Force
}

Write-Host "Installed Local Office Preview Enhanced to $pluginDir"
