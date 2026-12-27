# CitePane Zero-Dependency One-Click Installer for Google Antigravity (Windows PowerShell)
# Usage: .\scripts\install.ps1

$ErrorActionPreference = 'Stop'

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RepoRoot = Resolve-Path (Join-Path $ScriptDir '..')
$PluginDir = Join-Path $env:USERPROFILE '.gemini\config\plugins\citepane'

Write-Host "==> Installing CitePane (slim zero-dependency bundle) into $PluginDir" -ForegroundColor Cyan

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  Write-Error "Node.js (>= 22) is required. Install from https://nodejs.org/"
}

$NeedsBuild = (-not (Test-Path (Join-Path $RepoRoot 'dist\app.html'))) -or `
              (-not (Test-Path (Join-Path $RepoRoot 'dist\server.mjs'))) -or `
              (-not (Test-Path (Join-Path $RepoRoot 'assets\pdfjs\cmaps')))

if ($NeedsBuild) {
  Push-Location $RepoRoot
  try {
    if (-not (Test-Path (Join-Path $RepoRoot 'node_modules'))) {
      Write-Host "==> Installing build dependencies..." -ForegroundColor Yellow
      npm install
    }
    Write-Host "==> Building zero-dependency UI + Server bundles..." -ForegroundColor Yellow
    npm run build
  } finally {
    Pop-Location
  }
}

# Clean legacy node_modules/server from previous installs so plugin stays slim (~9 MB)
if (Test-Path $PluginDir) {
  foreach ($stale in @('node_modules', 'server')) {
    $stalePath = Join-Path $PluginDir $stale
    if (Test-Path $stalePath) { Remove-Item -Recurse -Force $stalePath }
  }
} else {
  New-Item -ItemType Directory -Force -Path $PluginDir | Out-Null
}

$ItemsToCopy = @(
  'plugin.json',
  'mcp_config.json',
  'LICENSE',
  'assets',
  'dist',
  'rules',
  'skills'
)

foreach ($item in $ItemsToCopy) {
  $src = Join-Path $RepoRoot $item
  $dst = Join-Path $PluginDir $item
  if (Test-Path $src) {
    if ((Get-Item $src).PSIsContainer) {
      New-Item -ItemType Directory -Force -Path $dst | Out-Null
      Copy-Item -Path (Join-Path $src '*') -Destination $dst -Recurse -Force
    } else {
      Copy-Item -Path $src -Destination $dst -Force
    }
  }
}

$totalMB = [math]::Round(((Get-ChildItem $PluginDir -Recurse -File | Measure-Object Length -Sum).Sum / 1MB), 2)
Write-Host ""
Write-Host "CitePane installed successfully! Total size: $totalMB MB (no node_modules needed!)" -ForegroundColor Green
Write-Host "Next steps:"
Write-Host "  1. Open Antigravity -> Customizations / Plugins -> enable 'CitePane'"
Write-Host "  2. Click '+' in the side pane and choose 'CitePane' (try the built-in Sample Paper!)"
