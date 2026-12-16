# OneNote COM helper for the end-to-end test. Keep this file ASCII-only so
# Windows PowerShell 5.1 can parse it regardless of the active code page.
param(
  [Parameter(Mandatory = $true)][string]$Command,
  [string]$PageId = '',
  [string]$InputFile = '',
  [string]$OutputFile = ''
)

$ErrorActionPreference = 'Stop'
$utf8 = New-Object Text.UTF8Encoding($false)

function Get-HierarchyText($app, [int]$scope) {
  $text = ''
  $app.GetHierarchy('', $scope, [ref]$text)
  return $text
}

function Find-PageSection($app) {
  try {
    $window = $app.Windows.CurrentWindow
    if ($window -and $window.CurrentSectionId) { return $window.CurrentSectionId }
  } catch {
    # Fall back to the first section when OneNote has no active window.
  }
  foreach ($scope in 4, 3, 5, 8, 16) {
    $text = ''
    try { $text = Get-HierarchyText $app $scope } catch { continue }
    if (-not $text) { continue }
    [xml]$hierarchy = $text
    $section = $hierarchy.SelectNodes("//*[local-name()='Section' and @ID]") | Select-Object -First 1
    if ($section) { return $section.GetAttribute('ID') }
  }
  throw 'No usable OneNote section found. Open a notebook first.'
}

$app = New-Object -ComObject OneNote.Application
try {
  switch ($Command) {
    'create' {
      $sectionId = Find-PageSection $app
      $newId = ''
      $app.CreateNewPage($sectionId, [ref]$newId, 0)
      if (-not $newId) { throw 'OneNote did not return a page ID' }
      Write-Output $newId
    }
    'read' {
      if (-not $PageId) { throw 'read requires PageId' }
      if (-not $OutputFile) { throw 'read requires OutputFile' }
      $xml = ''
      try { $app.GetPageContent($PageId, [ref]$xml, 1, 2) }
      catch { $app.GetPageContent($PageId, [ref]$xml, 1, 1) }
      [IO.File]::WriteAllText($OutputFile, $xml, $utf8)
      Write-Output "READ_OK $($xml.Length)"
    }
    'write' {
      if (-not $InputFile) { throw 'write requires InputFile' }
      $xml = [IO.File]::ReadAllText($InputFile, [Text.Encoding]::UTF8)
      $app.UpdatePageContent($xml, [datetime]::MinValue, 2, $false)
      Write-Output 'WRITE_OK'
    }
    'list' {
      $text = Get-HierarchyText $app 4
      if (-not $text) { throw 'GetHierarchy returned no XML' }
      [xml]$hierarchy = $text
      foreach ($node in $hierarchy.SelectNodes("//*[local-name()='Page' and contains(@name,'MarkdownAddIn')]")) {
        Write-Output ($node.GetAttribute('ID') + ' | ' + $node.GetAttribute('name'))
      }
    }
    'delete' {
      if (-not $PageId) { throw 'delete requires PageId' }
      $text = Get-HierarchyText $app 4
      if (-not $text) { throw 'GetHierarchy returned no XML' }
      [xml]$hierarchy = $text
      $nodes = @($hierarchy.SelectNodes("//*[@ID='$PageId']"))
      if ($nodes.Count -ne 1) { throw "Expected exactly one node for $PageId, found $($nodes.Count); refusing to delete" }
      if ($nodes[0].LocalName -ne 'Page') { throw "Node $PageId is not a Page; refusing to delete" }
      # deletePermanently=false: move the page to the OneNote recycle bin.
      $app.DeleteHierarchy($PageId, 0, $false)
      $verify = Get-HierarchyText $app 4
      if ($verify -match [regex]::Escape($PageId)) { throw "Page $PageId still present after deletion" }
      Write-Output 'DELETE_OK'
    }
    default { throw "Unknown command: $Command" }
  }
} finally {
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
