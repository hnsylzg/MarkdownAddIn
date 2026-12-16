param(
  [string]$Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path,
  [string]$Clsid = '{6B5D8C2E-9A44-4B7F-8C31-3D2E3F4A5B60}',
  [string]$ProgId = 'MarkdownAddIn.AddIn',
  [string]$FriendlyName = 'Markdown',
  [string]$Description = 'Markdown editing and incremental write-back for OneNote'
)

$ErrorActionPreference = 'Stop'

if (-not [Environment]::Is64BitProcess) {
  throw 'Run this script from 64-bit PowerShell to match the x64 OneNote COM host.'
}

function Assert-X64OneNote {
  $configPaths = @(
    'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
    'HKCU:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
  )
  foreach ($path in $configPaths) {
    $config = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
    if ($config -and $config.Platform) {
      if ($config.Platform -ne 'x64') {
        throw "Detected $($config.Platform) OneNote. Markdown requires 64-bit OneNote."
      }
      return
    }
  }

  $oneNote64 = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\ONENOTE.EXE'
  $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
  $oneNote86 = if ($pf86) { Join-Path $pf86 'Microsoft Office\root\Office16\ONENOTE.EXE' } else { '' }
  if ((Test-Path $oneNote86) -and -not (Test-Path $oneNote64)) {
    throw 'Detected 32-bit OneNote. Markdown requires 64-bit OneNote.'
  }
}
Assert-X64OneNote

function Find-AddInDll {
  param([string]$Base)
  $direct = Join-Path $Base 'MarkdownAddIn.dll'
  if (Test-Path -LiteralPath $direct) { return (Resolve-Path -LiteralPath $direct).Path }

  $frameworkBuild = Join-Path $Base 'desktop\MarkdownAddIn\bin\Release\net462\MarkdownAddIn.dll'
  if (Test-Path -LiteralPath $frameworkBuild) { return (Resolve-Path -LiteralPath $frameworkBuild).Path }

  $searchRoot = Join-Path $Base 'desktop\MarkdownAddIn\bin\Release'
  if (-not (Test-Path -LiteralPath $searchRoot)) { return $null }
  $found = Get-ChildItem -Path $searchRoot -Filter 'MarkdownAddIn.dll' -File -Recurse -ErrorAction SilentlyContinue |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1
  if ($found) { return $found.FullName }
  return $null
}

$addinDll = Find-AddInDll -Base $Root
if (-not $addinDll) {
  throw 'MarkdownAddIn.dll not found. Run npm run build:addin first.'
}

$peBytes = [IO.File]::ReadAllBytes($addinDll)
$peOffset = [BitConverter]::ToInt32($peBytes, 0x3C)
$machine = [BitConverter]::ToUInt16($peBytes, $peOffset + 4)
if ($machine -ne 0x8664) {
  throw "Add-in assembly is not x64 (PE machine 0x$(('{0:X4}' -f $machine))). Rebuild with PlatformTarget=x64."
}

$assemblyName = [Reflection.AssemblyName]::GetAssemblyName($addinDll).FullName
if (-not $assemblyName) {
  throw "Cannot read assembly metadata from $addinDll"
}

function Set-UserRegistryValue {
  param([string]$Path, [string]$Name, $Value, [Microsoft.Win32.RegistryValueKind]$Kind = [Microsoft.Win32.RegistryValueKind]::String)
  $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($Path)
  try { $key.SetValue($Name, $Value, $Kind) }
  finally { $key.Close() }
}

# Per-user registration using the classic .NET Framework COM host (mscoree.dll).
# This matches how proven OneNote add-ins load inside OneNote's DllHost surrogate.
$inprocPath = "Software\Classes\CLSID\$Clsid\InprocServer32"
Set-UserRegistryValue "Software\Classes\CLSID\$Clsid" '(default)' $ProgId
Set-UserRegistryValue "Software\Classes\CLSID\$Clsid" 'AppID' $Clsid
Set-UserRegistryValue $inprocPath '(default)' 'mscoree.dll'
Set-UserRegistryValue $inprocPath 'Assembly' $assemblyName
Set-UserRegistryValue $inprocPath 'Class' 'MarkdownAddIn.Connect'
Set-UserRegistryValue $inprocPath 'RuntimeVersion' 'v4.0.30319'
Set-UserRegistryValue $inprocPath 'ThreadingModel' 'Apartment'
Set-UserRegistryValue $inprocPath 'CodeBase' $addinDll
Set-UserRegistryValue "Software\Classes\CLSID\$Clsid\ProgID" '(default)' $ProgId

# OneNote loads COM add-ins out-of-process through the system DllHost surrogate.
Set-UserRegistryValue "Software\Classes\AppID\$Clsid" '(default)' ''
Set-UserRegistryValue "Software\Classes\AppID\$Clsid" 'DllSurrogate' ''

Set-UserRegistryValue "Software\Classes\$ProgId" '(default)' $FriendlyName
Set-UserRegistryValue "Software\Classes\$ProgId\CLSID" '(default)' $Clsid

# Office reads the unversioned key; some builds also mirror it under 16.0.
$addinKeys = @(
  "Software\Microsoft\Office\OneNote\AddIns\$ProgId",
  "Software\Microsoft\Office\16.0\OneNote\AddIns\$ProgId"
)
foreach ($addinKey in $addinKeys) {
  Set-UserRegistryValue $addinKey 'FriendlyName' $FriendlyName
  Set-UserRegistryValue $addinKey 'Description' $Description
  Set-UserRegistryValue $addinKey 'LoadBehavior' 3 ([Microsoft.Win32.RegistryValueKind]::DWord)
  Set-UserRegistryValue $addinKey 'CommandLineSafe' 1 ([Microsoft.Win32.RegistryValueKind]::DWord)
}

# Click-to-Run Office hides its TypeLib registrations from DllHost; add per-user repairs.
& (Join-Path $PSScriptRoot 'register-office-typelibs.ps1')

Write-Output 'Markdown add-in registered for current user.'
Write-Output "ProgID: $ProgId"
Write-Output "CLSID:  $Clsid"
Write-Output "COM:    $addinDll"
Write-Output 'Restart OneNote, then look for the Markdown tab on the ribbon.'
