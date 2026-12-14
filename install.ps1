$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$TargetDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\doc-viewer"

Write-Host "Installing Antigravity Doc Viewer plugin to: $TargetDir"
New-Item -ItemType Directory -Force -Path $TargetDir | Out-Null

$Items = @(
  "plugin.json",
  "mcp_config.json",
  "README.md",
  "LICENSE",
  "assets",
  "rules",
  "skills",
  "server",
  "sidecars",
  "ui"
)

foreach ($Item in $Items) {
  $Src = Join-Path $ScriptDir $Item
  $Dst = Join-Path $TargetDir $Item
  if (Test-Path $Src) {
    if (Test-Path $Dst) {
      Remove-Item -Recurse -Force $Dst
    }
    Copy-Item -Recurse -Force $Src $Dst
  }
}

Write-Host ""
Write-Host "Done! Installed to $TargetDir."
Write-Host "Antigravity will discover the plugin automatically (restart or toggle in Customizations if already running)."
