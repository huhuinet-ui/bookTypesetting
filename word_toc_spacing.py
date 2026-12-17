"""Office-only adjustment of measured sparse reference TOC pages."""

SCRIPT = r'''
function Test-SparseToc($entries) {
    $counts = @{}
    foreach ($entry in $entries) {
        $range = $entry.Paragraph.Range.Duplicate
        $range.Collapse(1)
        $page = [int]$range.Information(3)
        if (-not $counts.ContainsKey($page)) { $counts[$page] = 0 }
        $counts[$page] += $entry.Lines
    }
    if ($counts.Count -le 1) { return $false }
    foreach ($count in $counts.Values) { if ($count -lt 3) { return $true } }
    return $false
}
function Optimize-TocSpacing($document) {
    $entries = New-Object 'System.Collections.Generic.List[object]'
    $bookmarks = $document.Bookmarks
    for ($i=1; $i -le [int]$bookmarks.Count; $i++) {
        $bookmark = $bookmarks.Item($i)
        $name = [string]$bookmark.Name
        if ($name -notmatch '^toc1_(gap|row)_') { continue }
        $para = $bookmark.Range.Paragraphs.Item(1)
        $entries.Add([pscustomobject]@{Paragraph=$para;Gap=$name.StartsWith('toc1_gap_');Before=[single]$para.Format.SpaceBefore;After=[single]$para.Format.SpaceAfter;Lines=[Math]::Max(1,[int]$para.Range.ComputeStatistics(1))})
    }
    if (-not (Test-SparseToc $entries)) { return 1 }
    $gaps = @($entries | Where-Object { $_.Gap -and $_.Before -ge 0 -and $_.Before -lt 1000 -and $_.After -ge 0 -and $_.After -lt 1000 -and ($_.Before + $_.After) -gt 0 })
    if ($gaps.Count -eq 0) { return 1 }
    foreach ($ratio in @(0.8,0.6,0.4,0.2,0)) {
        foreach ($entry in $gaps) {
            $entry.Paragraph.Format.SpaceBefore = [single]([double]$entry.Before * $ratio)
            $entry.Paragraph.Format.SpaceAfter = [single]([double]$entry.After * $ratio)
        }
        $document.Repaginate()
        if (-not (Test-SparseToc $entries)) { return $ratio }
    }
    # A failed fit must not leave the whole directory compressed.
    foreach ($entry in $gaps) {
        $entry.Paragraph.Format.SpaceBefore = [single]$entry.Before
        $entry.Paragraph.Format.SpaceAfter = [single]$entry.After
    }
    $document.Repaginate()
    return 1
}
'''
