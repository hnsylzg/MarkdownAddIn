param(
  [string]$Source = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path,
  [string]$Target = (Join-Path $env:LOCALAPPDATA 'MarkdownAddIn\AddIn')
)

$ErrorActionPreference = 'Stop'

# Guard against quoted/trailing-backslash paths passed from cmd.exe (%~dp0\).
$Source = $Source.TrimEnd('"')
if ($Source.Length -gt 3 -and $Source.EndsWith('\')) {
  $Source = $Source.Substring(0, $Source.Length - 1)
}

if (-not [Environment]::Is64BitProcess) {
  throw 'Installer must run from 64-bit PowerShell to match the x64 OneNote COM host.'
}

if (-not (Test-Path -LiteralPath (Join-Path $Source 'MarkdownAddIn.dll'))) {
  throw "Payload is incomplete: MarkdownAddIn.dll not found under $Source"
}

# Fresh install/upgrade: use a stable per-user directory so COM registration stays valid.
Remove-Item -LiteralPath $Target -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $Target -Force | Out-Null

Get-ChildItem -LiteralPath $Source -Force |
  Where-Object { $_.Name -ne 'scripts' } |
  ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $Target -Recurse -Force }

$scriptTarget = Join-Path $Target 'scripts'
New-Item -ItemType Directory -Path $scriptTarget -Force | Out-Null
foreach ($name in @('register-addin.ps1', 'register-office-typelibs.ps1', 'unregister-addin.ps1', 'uninstall-addin.ps1')) {
  Copy-Item -LiteralPath (Join-Path $PSScriptRoot $name) -Destination $scriptTarget -Force
}

& (Join-Path $scriptTarget 'register-addin.ps1') -Root $Target

Write-Output "MarkdownAddIn add-in installed to $Target"
Write-Output 'Restart OneNote, then enable it under COM Add-ins if prompted.'
