# Excel Companion deploy script.
# Copies the project to a host folder (e.g. OneDrive) and bakes the public
# base URL into manifest.xml so Excel (web or desktop) can load it over HTTPS.
#
# Usage:
#   .\deploy.ps1 -Target "C:\Users\Mohamed\OneDrive\excel-companion" -BaseUrl "https://tenant.sharepoint.com/personal/me/Documents/excel-companion"
#   .\deploy.ps1            # reuses last settings from deploy-config.json

param(
  [string]$Target,
  [string]$BaseUrl
)

$ErrorActionPreference = "Stop"
$src = $PSScriptRoot
$configPath = Join-Path $src "deploy-config.json"

if (Test-Path $configPath) {
  $cfg = Get-Content $configPath -Raw | ConvertFrom-Json
  if (-not $Target) { $Target = $cfg.Target }
  if (-not $BaseUrl) { $BaseUrl = $cfg.BaseUrl }
}

if (-not $Target) {
  # try common OneDrive locations
  $candidates = @(
    "$env:OneDrive\excel-companion",
    "$env:USERPROFILE\OneDrive\excel-companion",
    "$env:USERPROFILE\OneDrive\Desktop\excel-companion"
  ) | Where-Object { Test-Path (Split-Path $_) }
  if ($candidates) { $Target = $candidates[0] }
}
if (-not $Target) { throw "No -Target given and no OneDrive folder found. Pass -Target <folder>." }
if (-not $BaseUrl) { throw "No -BaseUrl given. Pass the HTTPS URL that will serve this folder (see README)." }

$BaseUrl = $BaseUrl.TrimEnd("/")

# Copy files
foreach ($item in @("taskpane", "assets", "commands")) {
  $from = Join-Path $src $item
  $to = Join-Path $Target $item
  if (Test-Path $to) { Remove-Item $to -Recurse -Force }
  Copy-Item $from $to -Recurse -Force
}

# Manifest: replace __BASE_URL__ placeholder
$manifest = Get-Content (Join-Path $src "manifest.xml") -Raw
$manifest = $manifest.Replace("__BASE_URL__", $BaseUrl)
Set-Content -Path (Join-Path $Target "manifest.xml") -Value $manifest -Encoding UTF8

# Remember settings for next run
@{ Target = $Target; BaseUrl = $BaseUrl } | ConvertTo-Json | Set-Content $configPath -Encoding UTF8

Write-Host ""
Write-Host "Deployed to: $Target"
Write-Host "Base URL:    $BaseUrl"
Write-Host "Manifest:    $(Join-Path $Target 'manifest.xml')"
Write-Host ""
Write-Host "In Excel: Insert > Add-ins (My add-ins) > upload/select the manifest, or use the shared-catalog steps in README.md."
