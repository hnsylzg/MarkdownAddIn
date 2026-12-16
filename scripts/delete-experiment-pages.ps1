# One-off cleanup for the two pages created by scripts\writeback-test.ps1.
# Only the two IDs listed below may be deleted; no other page is touched.
$ErrorActionPreference = 'Stop'
$targetIds = @(
  '{30C22083-909C-494A-AF43-E19EC8523C81}{1}{E1952961878562856124821985859618741970405201}',
  '{30C22083-909C-494A-AF43-E19EC8523C81}{1}{E19532756930949604449620134099896655387150501}'
)

$app = New-Object -ComObject OneNote.Application
try {
  $hierarchyText = ''
  foreach ($scope in 4, 3, 5, 8, 16) {
    try {
      $app.GetHierarchy('', $scope, [ref]$hierarchyText)
      if ($hierarchyText -match '<[^>]+Page\b') { break }
    } catch { $hierarchyText = '' }
  }
  if (-not $hierarchyText) { throw 'GetHierarchy returned no XML.' }
  [xml]$hierarchy = $hierarchyText

  $found = @()
  foreach ($id in $targetIds) {
    $nodes = @($hierarchy.SelectNodes("//*[@ID='$id']"))
    Write-Output "Target $id : $($nodes.Count) node(s), name='$($nodes[0].GetAttribute('name'))', section='$($nodes[0].ParentNode.GetAttribute('ID'))'"
    if ($nodes.Count -ne 1) { throw "Expected exactly one node for $id; refusing to delete." }
    if ($nodes[0].LocalName -ne 'Page') { throw "Node $id is not a Page; refusing to delete." }
    $found += $id
  }
  if ($found.Count -ne 2) { throw 'Not all two experiment pages were found.' }

  foreach ($id in $found) {
    # deletePermanently=false: move the pages to the OneNote recycle bin (recoverable)
    $app.DeleteHierarchy($id, 0, $false)
    Write-Output "Moved to recycle bin: $id"
  }

  $verifyText = ''
  $app.GetHierarchy('', 4, [ref]$verifyText)
  foreach ($id in $found) {
    if ($verifyText -match [regex]::Escape($id)) { throw "Page $id still present after deletion." }
  }
  Write-Output 'Verified: both experiment pages are gone from the normal hierarchy (recoverable from the OneNote recycle bin).'
} finally {
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
