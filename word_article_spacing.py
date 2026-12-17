"""Office pagination correction for sparse endings of ordinary prose articles."""

SCRIPT = r'''
function Optimize-BodyEndings($document, $names) {
    $changed = $false
    foreach ($name in $names) {
        $script:currentBookmark=$name
        $startName = $name + '_bdy_start'
        $endName = $name + '_bdy_end'
        if (-not $document.Bookmarks.Exists($startName) -or -not $document.Bookmarks.Exists($endName)) { continue }
        $start = [int]$document.Bookmarks.Item($startName).Range.Start
        $finalPara = $document.Bookmarks.Item($endName).Range.Paragraphs.Item(1)
        $end = [int]$finalPara.Range.End
        $lastPage = [int]$document.Range($end-1,$end-1).Information(3)
        if ($lastPage -le [int]$document.Range($start,$start).Information(3)) { continue }
        $pageStart = [int]$document.GoTo(1,1,$lastPage).Start
        $tail = $document.Range([Math]::Max($start,$pageStart),$end)
        if ($tail.InlineShapes.Count -gt 0 -or $tail.Tables.Count -gt 0 -or $tail.Fields.Count -gt 0) { continue }
        $lines = [int]$tail.ComputeStatistics(1)
        if ($lines -lt 1 -or $lines -gt 3) { continue }
        $prose = New-Object 'System.Collections.Generic.List[object]'
        $marks = $document.Range($start,$end).Bookmarks
        for ($i=1; $i -le [int]$marks.Count; $i++) {
            $mark = $marks.Item($i)
            if (([string]$mark.Name).StartsWith($name+'_bdy_p_')) {
                $paragraph=$mark.Range.Paragraphs.Item(1)
                $prose.Add([pscustomobject]@{Paragraph=$paragraph;Position=[int]$paragraph.Range.Start})
            }
        }
        $ordered = @($prose.ToArray() | Sort-Object Position | Select-Object -Last 12)
        $paras = New-Object 'System.Collections.Generic.List[object]'
        foreach ($entry in $ordered) { $paras.Add($entry.Paragraph) }
        if ($paras.Count -eq 0) { continue }
        $spacing = Get-SpacingSnapshot $paras
        $fitted = $false
        foreach ($reduction in @(0.5,1.0,1.5,2.0)) {
            Set-ReducedSpacing $spacing ([single]$reduction)
            $document.Repaginate()
            if ([int]$document.Range($end-1,$end-1).Information(3) -lt $lastPage) { $fitted=$true; $changed=$true; break }
        }
        if ($fitted) { continue }
        Restore-ParagraphSpacing $spacing
        $document.Repaginate()
        # Protect only a final paragraph that fits on a text page.
        $lineCount = [int]$finalPara.Range.ComputeStatistics(1)
        $setup = $finalPara.Range.Sections.Item(1).PageSetup
        $height = [double]$setup.PageHeight - [double]$setup.TopMargin - [double]$setup.BottomMargin
        $lineHeight = [double]$finalPara.Format.LineSpacing
        if ($lineHeight -gt 0 -and $lineHeight -lt 1000 -and $lineCount*$lineHeight -le $height) {
            $finalPara.Format.KeepTogether = -1
            # An already-whole short conclusion needs its preceding paragraph.
            if ($lineCount -le 2 -and $paras.Count -gt 1) {
                $prior = $paras[$paras.Count-2]
                if ([int]$prior.Range.End -eq [int]$finalPara.Range.Start -and ([int]$prior.Range.ComputeStatistics(1)+$lineCount)*$lineHeight -le $height) {
                    $prior.Format.KeepTogether=-1; $prior.Format.KeepWithNext=-1
                }
            }
            $changed=$true
            $document.Repaginate()
        }
    }
    return $changed
}
'''
