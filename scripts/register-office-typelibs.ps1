# Registers Office/OneNote type libraries under HKCU for Click-to-Run Office.
# DllHost (the COM add-in surrogate) cannot see C2R's virtualized HKLM TypeLib
# entries, so OneNote COM callbacks and PIA marshaling fail without win64 paths.
# Only missing values are added; entries that already exist are left untouched.
# Values created here are journaled so uninstall removes only what this add-in
# added (and only while the value still matches), never other software's keys.
# Keep this file ASCII-only for Windows PowerShell 5.1.
param(
  [switch]$Quiet,
  [switch]$Unregister
)

$ErrorActionPreference = 'Stop'

$script:JournalPath = Join-Path (Join-Path $env:LOCALAPPDATA 'MarkdownAddIn') 'registered-typelibs.json'

function Set-UserRegistryValue {
  param([string]$Path, [string]$Name, [string]$Value)
  $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($Path)
  try {
    if ($Name -eq '(default)' -or [string]::IsNullOrEmpty($Name)) {
      $key.SetValue('', $Value, [Microsoft.Win32.RegistryValueKind]::String)
      try { $key.DeleteValue('(default)', $false) } catch { }
    } else {
      $key.SetValue($Name, $Value, [Microsoft.Win32.RegistryValueKind]::String)
    }
  } finally { $key.Close() }
}

function Remove-EmptyUserKey {
  param([string]$Path)
  $stopAt = 'Software\Classes\TypeLib'
  $current = $Path
  while ($current.Length -gt $stopAt.Length -and $current.StartsWith($stopAt + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($current)
    if (-not $key) {
      $index = $current.LastIndexOf('\')
      if ($index -le 0) { break }
      $current = $current.Substring(0, $index)
      continue
    }
    try { $empty = ($key.ValueCount -eq 0 -and $key.SubKeyCount -eq 0) }
    finally { $key.Close() }
    if (-not $empty) { break }
    try { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKey($current, $false) } catch { break }
    $index = $current.LastIndexOf('\')
    if ($index -le 0) { break }
    $current = $current.Substring(0, $index)
  }
}

if ($Unregister) {
  $removed = 0
  if (Test-Path -LiteralPath $script:JournalPath) {
    try {
      $raw = [System.IO.File]::ReadAllText($script:JournalPath)
      if ($raw.Trim()) {
        $entries = @(ConvertFrom-Json $raw)
        foreach ($entry in $entries) {
          $path = [string]$entry.Path
          $name = [string]$entry.Name
          $value = [string]$entry.Value
          if (-not $path) { continue }
          $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($path)
          if (-not $key) { continue }
          try { $current = $key.GetValue($name) }
          finally { $key.Close() }
          if ($null -eq $current -or [string]$current -ne $value) { continue }
          $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($path, $true)
          if (-not $key) { continue }
          $deleted = $false
          try {
            $key.DeleteValue($name, $false)
            $deleted = $true
          } catch { } finally { $key.Close() }
          if ($deleted) {
            $removed++
            Remove-EmptyUserKey $path
          }
        }
      }
    } catch { }
    Remove-Item -LiteralPath $script:JournalPath -Force -ErrorAction SilentlyContinue
  }
  if (-not $Quiet) {
    Write-Output ("Removed $removed type library entries created by this add-in.")
  }
  return
}

function First-Existing {
  param([string[]]$Candidates)
  foreach ($candidate in $Candidates) {
    if ($candidate -and (Test-Path -LiteralPath $candidate)) { return $candidate }
  }
  return $null
}

function Test-MachineTypeLibWin64 {
  param([string]$Guid, [string]$Version)
  $key = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey("SOFTWARE\Classes\TypeLib\$Guid\$Version\0\win64")
  if (-not $key) { return $false }
  try { return [bool]$key.GetValue('') }
  finally { $key.Close() }
}

$script:RecordedEntries = @()

# Only fills in missing values so registrations created by other software or a
# previous install are never overwritten.
function Set-UserRegistryValueIfMissing {
  param([string]$Path, [string]$Name, [string]$Value)
  $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($Path)
  if ($key) {
    try { $existing = $key.GetValue($Name) }
    finally { $key.Close() }
    if ($null -ne $existing -and [string]$existing -ne '') { return $false }
  }
  Set-UserRegistryValue $Path $Name $Value
  $storedName = $Name
  if ($storedName -eq '(default)') { $storedName = '' }
  $script:RecordedEntries += [pscustomobject]@{ Path = $Path; Name = $storedName; Value = $Value }
  return $true
}

$c2r = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
$installRoot = $null
if ($c2r -and $c2r.InstallationPath) { $installRoot = $c2r.InstallationPath.TrimEnd('\') }
$programFiles = $env:ProgramFiles
$programFilesX86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')

$officeRoots = @()
if ($installRoot) { $officeRoots += $installRoot }
$officeRoots += (Join-Path $programFiles 'Microsoft Office\root\Office16')
if ($programFilesX86) { $officeRoots += (Join-Path $programFilesX86 'Microsoft Office\root\Office16') }

$oneNoteExe = $null
$mso64 = $null
$mso32 = $null
foreach ($root in $officeRoots) {
  if (-not $oneNoteExe) { $oneNoteExe = First-Existing @((Join-Path $root 'ONENOTE.EXE')) }
  $vfsRoot = Split-Path -Parent (Split-Path -Parent $root)
  if (-not $mso64) {
    $mso64 = First-Existing @(
      (Join-Path $vfsRoot 'vfs\ProgramFilesCommonX64\Microsoft Shared\OFFICE16\MSO.DLL'),
      (Join-Path $programFiles 'Microsoft Office\root\vfs\ProgramFilesCommonX64\Microsoft Shared\OFFICE16\MSO.DLL')
    )
  }
  if (-not $mso32) {
    $mso32 = First-Existing @(
      (Join-Path $vfsRoot 'vfs\ProgramFilesCommonX86\Microsoft Shared\OFFICE16\MSO.DLL'),
      (Join-Path $programFilesX86 'Microsoft Office\root\vfs\ProgramFilesCommonX86\Microsoft Shared\OFFICE16\MSO.DLL')
    )
  }
}
$addInDesigner = First-Existing @(
  (Join-Path $programFiles 'Common Files\DESIGNER\MSADDNDR.OLB'),
  (Join-Path $programFilesX86 'Common Files\DESIGNER\MSADDNDR.OLB')
)

$repaired = @()
$missing = @()

if ($oneNoteExe) {
  $guid = '{F2A7EE29-8BF6-4a6d-83F1-098E366C709C}'
  $version = '1.0'
  if (-not (Test-MachineTypeLibWin64 $guid $version)) {
    $base = "Software\Classes\TypeLib\$guid\$version"
    $source = "$oneNoteExe\2"
    $wrote = $false
    if (Set-UserRegistryValueIfMissing $base '(default)' 'Microsoft OneNote 16.0 Object Library') { $wrote = $true }
    if (Set-UserRegistryValueIfMissing "$base\0\win32" '(default)' $source) { $wrote = $true }
    if (Set-UserRegistryValueIfMissing "$base\0\win64" '(default)' $source) { $wrote = $true }
    if (Set-UserRegistryValueIfMissing $base 'FLAGS' '0') { $wrote = $true }
    if ($wrote) { $repaired += "OneNote TypeLib ($guid)" }
  }
} else { $missing += 'ONENOTE.EXE' }

if ($oneNoteExe) {
  $guid = '{0EA692EE-BB50-4E3C-AEF0-356D91732725}'
  $version = '1.1'
  if (-not (Test-MachineTypeLibWin64 $guid $version)) {
    $base = "Software\Classes\TypeLib\$guid\$version"
    $source = "$oneNoteExe\3"
    $wrote = $false
    if (Set-UserRegistryValueIfMissing $base '(default)' 'Microsoft OneNote 15.0 Object Library') { $wrote = $true }
    if (Set-UserRegistryValueIfMissing "$base\0\win32" '(default)' $source) { $wrote = $true }
    if (Set-UserRegistryValueIfMissing "$base\0\win64" '(default)' $source) { $wrote = $true }
    if (Set-UserRegistryValueIfMissing $base 'FLAGS' '0') { $wrote = $true }
    if ($wrote) { $repaired += "OneNote 15 TypeLib ($guid)" }
  }
} else { $missing += 'ONENOTE.EXE' }

if ($mso64) {
  $guid = '{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}'
  $version = '2.8'
  if (-not (Test-MachineTypeLibWin64 $guid $version)) {
    $base = "Software\Classes\TypeLib\$guid\$version"
    $wrote = $false
    if (Set-UserRegistryValueIfMissing $base '(default)' 'Microsoft Office 16.0 Object Library') { $wrote = $true }
    if ($mso32) {
      if (Set-UserRegistryValueIfMissing "$base\0\win32" '(default)' $mso32) { $wrote = $true }
    }
    if (Set-UserRegistryValueIfMissing "$base\0\win64" '(default)' $mso64) { $wrote = $true }
    if (Set-UserRegistryValueIfMissing $base 'FLAGS' '0') { $wrote = $true }
    if ($wrote) { $repaired += "Office Object Library ($guid)" }
  }
} else { $missing += 'MSO.DLL (x64)' }

if ($addInDesigner) {
  $guid = '{AC0714F2-3D04-11D1-AE7D-00A0C90F26F4}'
  $version = '1.0'
  if (-not (Test-MachineTypeLibWin64 $guid $version)) {
    $base = "Software\Classes\TypeLib\$guid\$version"
    $wrote = $false
    if (Set-UserRegistryValueIfMissing $base '(default)' 'Microsoft Add-In Designer') { $wrote = $true }
    if (Set-UserRegistryValueIfMissing "$base\0\win64" '(default)' $addInDesigner) { $wrote = $true }
    if (Set-UserRegistryValueIfMissing $base 'FLAGS' '0') { $wrote = $true }
    if ($wrote) { $repaired += "Add-In Designer ($guid)" }
  }
} else { $missing += 'MSADDNDR.OLB' }

if ($script:RecordedEntries.Count -gt 0) {
  $journalDir = Split-Path -Parent $script:JournalPath
  if (-not (Test-Path -LiteralPath $journalDir)) {
    New-Item -ItemType Directory -Path $journalDir -Force | Out-Null
  }
  $existingEntries = @()
  if (Test-Path -LiteralPath $script:JournalPath) {
    try {
      $raw = [System.IO.File]::ReadAllText($script:JournalPath)
      if ($raw.Trim()) { $existingEntries = @(ConvertFrom-Json $raw) }
    } catch { $existingEntries = @() }
  }
  $merged = New-Object System.Collections.ArrayList
  foreach ($entry in $existingEntries) {
    $entryPath = [string]$entry.Path
    $entryName = [string]$entry.Name
    if (-not $entryPath) { continue }
    $replaced = $false
    foreach ($recorded in $script:RecordedEntries) {
      if ($recorded.Path -eq $entryPath -and $recorded.Name -eq $entryName) { $replaced = $true; break }
    }
    if (-not $replaced) {
      [void]$merged.Add([pscustomobject]@{ Path = $entryPath; Name = $entryName; Value = [string]$entry.Value })
    }
  }
  foreach ($recorded in $script:RecordedEntries) { [void]$merged.Add($recorded) }
  $json = ConvertTo-Json -InputObject @($merged.ToArray()) -Depth 4
  [System.IO.File]::WriteAllText($script:JournalPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

if (-not $Quiet) {
  if ($repaired.Count -gt 0) {
    Write-Output ('Registered Office type libraries for current user: ' + ($repaired -join ', '))
  } else {
    Write-Output 'Office type libraries already available (no repair needed).'
  }
  if ($missing.Count -gt 0) {
    Write-Output ('Skipped missing Office components: ' + ($missing -join ', '))
  }
}
