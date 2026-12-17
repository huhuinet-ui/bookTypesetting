"""Read final document page numbers using nonprinting bookmarks and Office."""
import json
import gc
import os
from pathlib import Path
import subprocess
import tempfile
import shutil
from word_toc_spacing import SCRIPT as TOC_SPACING_SCRIPT
from word_article_spacing import SCRIPT as BODY_SPACING_SCRIPT


SCRIPT = r'''
param([string]$ConfigPath)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$config = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
$app = $null
$document = $null
$stage = '启动排版引擎'
$currentBookmark = ''
function Get-ParagraphItems($range) {
    # WPS's COM enumerator can throw InvalidCastException. Use the documented
    # one-based Item API and return a .NET array without enumerating COM objects.
    $items = New-Object 'System.Collections.Generic.List[object]'
    $collection = $range.Paragraphs
    for ($i=1; $i -le [int]$collection.Count; $i++) {
        $items.Add($collection.Item($i))
    }
    return ,$items.ToArray()
}
function Get-SpacingSnapshot($paragraphs) {
    $entries = New-Object 'System.Collections.Generic.List[object]'
    foreach ($para in $paragraphs) {
        $raw = $para.Format.SpaceAfter
        $value = [single]0
        $valid = $null -ne $raw
        try {
            $value = [single]$raw
            $valid = $valid -and -not [single]::IsNaN($value) -and -not [single]::IsInfinity($value) -and $value -ge 0 -and $value -lt 1000
        } catch { $valid = $false }
        # wdUndefined and other non-writable values must never be restored.
        $entries.Add([pscustomobject]@{Paragraph=$para;Original=$value;Valid=$valid;Changed=$false})
    }
    return ,$entries.ToArray()
}
function Set-ReducedSpacing($entries, [single]$reduction) {
    foreach ($entry in $entries) {
        if (-not $entry.Valid) { continue }
        $base = [double]$entry.Original
        # Use Double arithmetic explicitly: Max(0, Single) otherwise selects
        # the integer overload in Windows PowerShell and rounds fractional pt.
        $delta = [Math]::Min([double]$reduction, [double]($base*0.2))
        $next = [single][Math]::Max([double]0, [double]($base-$delta))
        if ($next -ne $base) {
            # Office's COM setter takes Single, not a boxed array value.
            $entry.Paragraph.Format.SpaceAfter = [single]$next
            $entry.Changed = $true
        }
    }
}
function Restore-ParagraphSpacing($entries) {
    foreach ($entry in $entries) {
        if ($entry.Changed) {
            $entry.Paragraph.Format.SpaceAfter = [single]$entry.Original
            $entry.Changed = $false
        }
    }
}
# TOC spacing helpers
try {
    # Use WPS when installed, matching the app commonly used to print the DOCX.
    $engines = @('kwps.Application', 'Word.Application')
    if ($config.engine) { $engines = @($config.engine) }
    $selected = $null
    foreach ($engine in $engines) {
        try {
            $app = New-Object -ComObject $engine
            $selected = $engine
            break
        } catch { $lastError = $_.Exception.Message }
    }
    if ($null -eq $app) { throw ('无法启动 WPS 或 Microsoft Word：' + $lastError) }
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $stage = '打开并分页文档'
    $document = $app.Documents.Open($config.document, $false, $false)
    $document.Repaginate()
    [void]$document.Fields.Update()
    $document.Repaginate()
    # Optimize only measured sparse article endings, never headings or images.
    $changed = $false
    $spacingRollbacks = @()
    foreach ($name in $config.bookmarks) {
        $stage = '优化附录分页'
        $currentBookmark = $name
        $bodyName = $name + '_apx_body'
        $endName = $name + '_apx_end'
        if (-not $document.Bookmarks.Exists($bodyName) -or -not $document.Bookmarks.Exists($endName)) { continue }
        $start = [int]$document.Bookmarks.Item($bodyName).Range.Start
        $end = [int]$document.Bookmarks.Item($endName).Range.Paragraphs.Item(1).Range.End
        $article = $document.Range($start, $end)
        if ($article.InlineShapes.Count -gt 0 -or $article.Tables.Count -gt 0 -or $article.Fields.Count -gt 0) { continue }
        # Re-evaluate short paragraph protection using Office's real line count.
        foreach ($para in (Get-ParagraphItems $article)) {
            # Office may ignore Unicode word joiners for CJK. Only when the
            # actual last line has one letter, move the preceding letter down
            # with a soft line break. Keep the paragraph and all font runs.
            $text=$para.Range.Text.TrimEnd([char]13,[char]7)
            $letters=[regex]::Matches($text,'[\p{L}\p{N}]')
            if ($letters.Count -ge 2) {
                $before=$letters[$letters.Count-2].Index
                $lastLetter=$letters[$letters.Count-1].Index
                $beforePosition=[int]$para.Range.Start+[int]$before
                $lastPosition=[int]$para.Range.Start+[int]$lastLetter
                $a=$document.Range($beforePosition,$beforePosition)
                $b=$document.Range($lastPosition,$lastPosition)
                $ya=[double]$a.Information(6);$yb=[double]$b.Information(6)
                if ($ya -ge 0 -and $yb -ge 0 -and [int]$a.Information(3) -eq [int]$b.Information(3) -and [Math]::Abs($ya-$yb) -gt 1) {
                    $a.InsertBefore([string][char]11)
                }
            }
            $count=[int]$para.Range.ComputeStatistics(1)
            if ($count -ge 1 -and $count -le 6) { $para.Format.KeepTogether = -1 }
        }
        $document.Repaginate()
        $end=$document.Bookmarks.Item($endName).Range.Paragraphs.Item(1).Range.End
        $article=$document.Range($start,$end)
        $changed = $true
        $last = $document.Range($end-1, $end-1)
        $lastPage = [int]$last.Information(3)
        # Information(3) is the *active end* page. Query a collapsed range,
        # otherwise a multi-page article looks as though it starts on its last page.
        if ($lastPage -le [int]$document.Range($start,$start).Information(3)) { continue }
        $tailStart = $null
        foreach ($para in (Get-ParagraphItems $article)) {
            $r = $para.Range.Duplicate
            $r.Collapse(1)
            if ([int]$r.Information(3) -eq $lastPage) { $tailStart = $para.Range.Start; break }
        }
        if ($null -eq $tailStart) { continue }
        $tail = $document.Range($tailStart, $end)
        if ([int]$tail.ComputeStatistics(1) -gt 4) { continue }
        $paras = Get-ParagraphItems $article
        $spacing = Get-SpacingSnapshot $paras
        $fitted = $false
        foreach ($reduction in @(0.5, 1.0, 1.5, 2.0)) {
            Set-ReducedSpacing $spacing ([single]$reduction)
            $document.Repaginate()
            if ([int]$document.Range($end-1,$end-1).Information(3) -lt $lastPage) { $fitted = $true; $changed = $true; break }
        }
        if (-not $fitted) {
            $stage = '恢复附录段后间距'
            Restore-ParagraphSpacing $spacing
            $spacingRollbacks += $name
            $stage = '调整附录篇末分页'
            # A failed fit must not leave the article compressed. Bring one
            # preceding paragraph over instead of a page of only a few lines.
            for ($j=0; $j -lt $paras.Count-1; $j++) {
                if ($paras[$j+1].Range.Start -ge $tailStart) {
                    for ($k=$j; $k -lt $paras.Count-1; $k++) {
                        $paras[$k].Format.KeepWithNext = -1
                        $paras[$k].Format.KeepTogether = -1
                    }
                    $changed = $true
                    break
                }
            }
            $document.Repaginate()
        }
    }
    $stage = '优化正文篇末分页'
    if (Optimize-BodyEndings $document $config.bookmarks) { $changed=$true }
    $stage = '优化目录章节留白'
    $tocSpacingRatio = Optimize-TocSpacing $document
    if ($tocSpacingRatio -lt 1) { $changed = $true }
    if ($changed) { $document.Save() }
    $pages = @{}
    $physical = @{}
    foreach ($name in $config.bookmarks) {
        $stage = '读取最终页码'
        $currentBookmark = $name
        if (-not $document.Bookmarks.Exists($name)) { throw ('缺少分页书签：' + $name) }
        $range = $document.Bookmarks.Item($name).Range
        $range.Collapse(1)
        # 1 is the printed (section-adjusted) page; 3 is the physical page.
        $pages[$name] = [int]$range.Information(1)
        $physical[$name] = [int]$range.Information(3)
    }
    $total = [int]$document.ComputeStatistics(2)
    if ($config.pdf) { $document.SaveAs([ref]$config.pdf, [ref]17) }
    @{pages=$pages;physical=$physical;total=$total;engine=$selected;changed=$changed;spacingRollbacks=$spacingRollbacks;tocSpacingRatio=$tocSpacingRatio} |
        ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $config.result -Encoding UTF8
} catch {
    # Write structured UTF-8 instead of relying on the console's code page.
    @{error=$_.Exception.Message;stage=$stage;engine=$selected;bookmark=$currentBookmark;
      line=$_.InvocationInfo.ScriptLineNumber;statement=$_.InvocationInfo.Line.Trim()} |
        ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $config.result -Encoding UTF8
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $document) { $document.Close($false) | Out-Null }
    if ($null -ne $app) { $app.Quit() | Out-Null }
}
'''

SCRIPT = SCRIPT.replace('# TOC spacing helpers', TOC_SPACING_SCRIPT + BODY_SPACING_SCRIPT)


class OfficeAutomationError(RuntimeError):
    def __init__(self, report):
        self.report = report
        detail = '{}（{}，{}，脚本第 {} 行）：{}'.format(
            report['stage'], report.get('engine') or '未启动',
            report.get('bookmark') or '无书签', report.get('line', '?'), report['error'])
        super().__init__('Word/WPS 最终分页校验失败：' + detail)


def inspect_document(path, bookmarks, engine=None, pdf=None):
    """Retry a WPS interface mismatch with Word, retaining full optimization."""
    bookmarks = list(bookmarks)
    try:
        return _inspect_document(path, bookmarks, engine, pdf)
    except OfficeAutomationError as error:
        report = error.report
        compatibility_error = any(text in report['error'].lower() for text in (
            'specified cast is not valid', 'invalidcastexception', 'e_nointerface',
            'disp_e_typemismatch', '类型不匹配', '类型转换'))
        if report.get('engine') != 'kwps.Application' or not compatibility_error:
            raise
        print('WPS 自动化接口不兼容，正在切换 Microsoft Word 完整校验分页。', flush=True)
        try:
            return _inspect_document(path, bookmarks, 'Word.Application', pdf)
        except RuntimeError as fallback_error:
            raise RuntimeError('{}；Microsoft Word 备用校验也未完成：{}'.format(
                error, fallback_error)) from fallback_error


def _inspect_document(path, bookmarks, engine=None, pdf=None):
    """Promote edits only after Office returns a complete successful result."""
    with tempfile.TemporaryDirectory(prefix='book-pagination-') as directory:
        root = Path(directory)
        script = root / 'measure.ps1'
        config = root / 'config.json'
        result = root / 'result.json'
        working = root / 'book.docx'
        shutil.copyfile(path, working)
        script.write_text(SCRIPT, encoding='utf-8-sig')
        config.write_text(json.dumps({
            'document': str(working.resolve()), 'bookmarks': list(bookmarks),
            'engine': engine, 'pdf': os.path.abspath(str(pdf)) if pdf else None,
            'result': str(result),
        }, ensure_ascii=False), encoding='utf-8-sig')
        process = subprocess.run(
            ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script), str(config)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=360)
        report = json.loads(result.read_text(encoding='utf-8-sig')) if result.is_file() else None
        if report and report.get('error'):
            raise OfficeAutomationError(report)
        if process.returncode or report is None:
            raw = process.stderr or process.stdout
            message = raw.decode('utf-8', 'replace').strip()
            raise RuntimeError('Word/WPS 最终分页校验失败：' + message)
        if report.get('changed'):
            shutil.copyfile(working, path)
        return report


def measured_pages(result, anchors):
    """Use printed page numbers, never physical positions in the PDF."""
    missing = [name for name, _ in anchors if name not in result['pages']]
    if missing:
        raise RuntimeError('分页校验缺少书签：' + ', '.join(missing))
    return {title: int(result['pages'][name]) for name, title in anchors}


def save_paginated(build, output, inspect=inspect_document, max_passes=6, page_digits=None):
    """Rebuild until TOC and title parity agree with the complete final layout."""
    page_map, pad, engine = {}, (int(page_digits) if page_digits is not None else 3), None
    previous = set()
    output = Path(output)
    with tempfile.TemporaryDirectory(prefix='book-final-', dir=str(output.parent)) as directory:
        candidate = Path(directory) / 'book.docx'
        for attempt in range(max_passes):
            print('分页第 {} 轮：组装书稿和图片'.format(attempt+1), flush=True)
            document, anchors = build(page_map, pad)
            print('分页第 {} 轮：保存 Word 文件'.format(attempt+1), flush=True)
            document.save(str(candidate))
            # Release embedded image blobs before Office opens the same large book.
            del document
            gc.collect()
            print('分页第 {} 轮：调用 Office 校验页码'.format(attempt+1), flush=True)
            result = inspect(candidate, [name for name, _ in anchors], engine=engine)
            engine = result['engine']
            actual = measured_pages(result, anchors)
            # Include the remaining body pages, not the front matter, in padding.
            first = anchors[0][0] if anchors else None
            body_total = result['total'] - result['physical'][first] + result['pages'][first] if first else result['total']
            actual_pad = max(1, int(page_digits)) if page_digits is not None else max(1, len(str(max(body_total, result['physical'][first]-1 if first else 0))))
            if actual == page_map and actual_pad == pad:
                os.replace(str(candidate), str(output))
                return actual, body_total, pad, engine
            state = (tuple(sorted(actual.items())), actual_pad)
            if state in previous:
                break
            previous.add(state)
            page_map, pad = actual, actual_pad
    raise RuntimeError('整本书的分页尚未稳定，已停止导出，避免目录页码或标题左右位置错误。请检查临界换页处的长标题、图片和字体。')
