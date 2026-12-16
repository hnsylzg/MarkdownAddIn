# Write-back experiment: creates NEW test pages only and never touches existing notes.
#   powershell -File scripts\writeback-test.ps1
# Optional: -Variants ids,noids   (default: both)
#           -Reuse                write again to the page this script created earlier (tmp\writeback-<label>.page)
param(
  [string]$Root = (Split-Path -Parent $PSScriptRoot),
  [string]$Variants = 'ids,noids',
  [switch]$Reuse
)
$ErrorActionPreference = 'Stop'
$utf8 = New-Object Text.UTF8Encoding($false)
$sampleFile = Join-Path $Root 'sample-page.xml'
$tmpDir = Join-Path $Root 'tmp'

$app = New-Object -ComObject OneNote.Application
try {
  # Locate the section that holds the sample page; the test pages are created there.
  $hierarchyText = ''
  foreach ($scope in 4, 3, 5, 8, 16) {
    try {
      $app.GetHierarchy('', $scope, [ref]$hierarchyText)
      if ($hierarchyText -match '<[^>]+Page\b') { break }
    } catch { $hierarchyText = '' }
  }
  if (-not $hierarchyText) { throw 'GetHierarchy returned no XML.' }
  [xml]$hierarchy = $hierarchyText

  $sampleId = [regex]::Match([IO.File]::ReadAllText($sampleFile), '<one:Page\b[^>]*\bID="([^"]*)"').Groups[1].Value
  if (-not $sampleId) { throw 'sample-page.xml has no Page ID.' }
  $anchor = $hierarchy.SelectSingleNode("//*[@ID='$sampleId']")
  if (-not $anchor) { throw "Sample page $sampleId not found in hierarchy." }
  $sectionId = $anchor.ParentNode.GetAttribute('ID')
  if (-not $sectionId) { throw 'Could not resolve the section of the sample page.' }

  foreach ($label in $Variants.Split(',')) {
    $label = $label.Trim()
    $inFile = Join-Path $tmpDir "test-page-$label.xml"
    $outFile = Join-Path $tmpDir "writeback-$label.xml"
    $pageFile = Join-Path $tmpDir "writeback-$label.page"
    if (-not (Test-Path $inFile)) { Write-Output "$label : missing $inFile"; continue }

    $pageId = ''
    if ($Reuse -and (Test-Path $pageFile)) {
      # Only a page created by an earlier run of this script may be reused.
      $pageId = [IO.File]::ReadAllText($pageFile).Trim()
      if (-not $pageId) { throw "No page id recorded in $pageFile." }
    } else {
      $app.CreateNewPage($sectionId, [ref]$pageId, 0)
      [IO.File]::WriteAllText($pageFile, $pageId, $utf8)
    }

    # Point the generated XML at the freshly created page, then verify before writing.
    $xml = [IO.File]::ReadAllText($inFile, [Text.Encoding]::UTF8)
    $fixed = [regex]::new('(<one:Page\b[^>]*\bID=")[^"]*(")').Replace($xml, ('${1}' + $pageId + '${2}'), 1)
    $target = [regex]::Match($fixed, '<one:Page\b[^>]*\bID="([^"]*)"').Groups[1].Value
    if ($target -ne $pageId) { throw "Refusing to write: XML targets '$target', created page is '$pageId'." }

    $status = ''
    try { $app.UpdatePageContent($fixed, 2); $status = 'OK (xsd2013)' }
    catch {
      $first = $_.Exception.Message
      try { $app.UpdatePageContent($fixed); $status = "OK (default schema); xsd2013 failed: $first" }
      catch { $status = 'ERROR xsd2013: ' + $first + ' | default: ' + $_.Exception.Message }
    }

    $after = ''
    try { $app.GetPageContent($pageId, [ref]$after, 1, 2) } catch { $app.GetPageContent($pageId, [ref]$after, 1, 1) }
    [IO.File]::WriteAllText($outFile, $after, $utf8)
    Write-Output "$label : page=$pageId"
    Write-Output "$label : update=$status"
    Write-Output "$label : readback=$($after.Length) chars -> $outFile"
  }
} finally {
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
