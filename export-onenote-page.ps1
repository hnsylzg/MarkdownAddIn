$ErrorActionPreference = 'Stop'
$outFile = 'C:\Users\lzg\CodeBuddy\MarkdownAddIn\sample-page.xml'

$app = New-Object -ComObject OneNote.Application
try {
    # Try common HierarchyScope values until page nodes appear.
    $hierarchyText = ''
    foreach ($scope in 4, 3, 5, 8, 16) {
        try {
            $app.GetHierarchy('', $scope, [ref]$hierarchyText)
            if ($hierarchyText -match '<[^>]+Page\b') { break }
        } catch { $hierarchyText = '' }
    }
    if (-not $hierarchyText) { throw 'GetHierarchy returned no XML.' }

    [xml]$hierarchy = $hierarchyText
    $pages = @($hierarchy.SelectNodes("//*[local-name()='Page' and @lastModifiedTime]"))
    if ($pages.Count -eq 0) { throw 'No pages with lastModifiedTime found.' }

    $latest = $pages | Sort-Object {
        [datetime]::Parse($_.GetAttribute('lastModifiedTime'),
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::AdjustToUniversal)
    } -Descending | Select-Object -First 1

    $pageId = $latest.GetAttribute('ID')
    $pageXml = ''
    try { $app.GetPageContent($pageId, [ref]$pageXml, 1, 2) } # piAll, xsd2013
    catch { $app.GetPageContent($pageId, [ref]$pageXml, 1, 1) }

    [IO.File]::WriteAllText($outFile, $pageXml, (New-Object Text.UTF8Encoding($false)))
    Write-Output "PageID=$pageId"
    Write-Output "LastModified=$($latest.GetAttribute('lastModifiedTime'))"
    Write-Output "Saved=$outFile ($((Get-Item $outFile).Length) bytes)"
} finally {
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
