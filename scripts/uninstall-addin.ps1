param(
  [string]$Target = (Join-Path $env:LOCALAPPDATA 'MarkdownAddIn\AddIn')
)

$ErrorActionPreference = 'Stop'

if (-not [Environment]::Is64BitProcess) {
  throw 'Uninstaller must run from 64-bit PowerShell to match the x64 OneNote COM host.'
}

$unregister = Join-Path $Target 'scripts\unregister-addin.ps1'
if (-not (Test-Path -LiteralPath $unregister)) {
  $unregister = Join-Path $PSScriptRoot 'unregister-addin.ps1'
}
& $unregister -Root $Target

$typeLibs = Join-Path $Target 'scripts\register-office-typelibs.ps1'
if (-not (Test-Path -LiteralPath $typeLibs)) {
  $typeLibs = Join-Path $PSScriptRoot 'register-office-typelibs.ps1'
}
if (Test-Path -LiteralPath $typeLibs) {
  & $typeLibs -Unregister -Quiet
}

foreach ($path in @('Software\MarkdownAddIn\Settings')) {
  try {
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($path, $false)
    Write-Output "Removed HKCU\$path"
  } catch {
    Write-Output "Not present: HKCU\$path"
  }
}

Remove-Item -LiteralPath $Target -Recurse -Force -ErrorAction SilentlyContinue
Write-Output "MarkdownAddIn add-in files removed from $Target"
Write-Output 'Restart OneNote to complete uninstallation.'
