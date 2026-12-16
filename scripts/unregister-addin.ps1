param(
  [string]$Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path,
  [string]$Clsid = '{6B5D8C2E-9A44-4B7F-8C31-3D2E3F4A5B60}',
  [string]$ProgId = 'MarkdownAddIn.AddIn'
)

$ErrorActionPreference = 'Stop'

if (-not [Environment]::Is64BitProcess) {
  throw 'Run this script from 64-bit PowerShell to match the x64 OneNote COM host.'
}

$paths = @(
  "Software\Microsoft\Office\OneNote\AddIns\$ProgId",
  "Software\Microsoft\Office\16.0\OneNote\AddIns\$ProgId",
  "Software\Classes\CLSID\$Clsid",
  "Software\Classes\AppID\$Clsid",
  "Software\Classes\$ProgId"
)
foreach ($path in $paths) {
  try {
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($path, $false)
    Write-Output "Removed HKCU\$path"
  } catch {
    Write-Output "Not present: HKCU\$path"
  }
}

Write-Output 'MarkdownAddIn add-in registration removed. Restart OneNote to unload it.'
