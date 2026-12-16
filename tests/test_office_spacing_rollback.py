"""Run the real PowerShell spacing helpers against a strict Office-like setter.

No Office process is started. The fake property accepts only System.Single and
rejects sentinel values, reproducing failures that Python-only mocks would miss.
"""
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unittest

from word_pagination import SCRIPT


STRICT_SETTER = r'''
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
public sealed class StrictSpacingFormat {
    private float spacing;
    public int Writes { get; private set; }
    public List<float> Values { get; private set; }
    public StrictSpacingFormat(float original) {
        spacing = original;
        Values = new List<float>();
    }
    public object SpaceAfter {
        get { return spacing; }
        set {
            if (!(value is float)) {
                throw new InvalidCastException("Specified cast is not valid: SpaceAfter requires System.Single.");
            }
            float number = (float)value;
            if (float.IsNaN(number) || float.IsInfinity(number) || number < 0 || number >= 1000) {
                throw new ArgumentOutOfRangeException("SpaceAfter", "Do not write Office spacing sentinels.");
            }
            spacing = number;
            Writes++;
            Values.Add(number);
        }
    }
}
'@
function New-TestParagraph([single]$original) {
    return [pscustomobject]@{Format=(New-Object StrictSpacingFormat($original))}
}
'''


@unittest.skipUnless(shutil.which('powershell.exe'), 'Windows PowerShell is required')
class OfficeSpacingRollbackTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        first_function = re.search(r'^function\s+', SCRIPT, re.M)
        main_try = re.search(r'^try\s*\{', SCRIPT, re.M)
        if first_function is None or main_try is None:
            raise AssertionError('Cannot find PowerShell helper definitions')
        cls.helpers = SCRIPT[first_function.start():main_try.start()]
        for name in ('Get-SpacingSnapshot', 'Set-ReducedSpacing', 'Restore-ParagraphSpacing'):
            if not re.search(r'^function\s+' + re.escape(name) + r'\b', cls.helpers, re.M):
                raise AssertionError('Missing production helper: ' + name)

    def run_spacing(self, scenario):
        script = (
            "$ErrorActionPreference='Stop'\n"
            "[Console]::OutputEncoding=New-Object System.Text.UTF8Encoding($false)\n"
            + STRICT_SETTER + '\n' + self.helpers + '\n' + scenario
        )
        with tempfile.TemporaryDirectory(prefix='spacing-rollback-') as directory:
            path = Path(directory)/'test.ps1'
            path.write_text(script, encoding='utf-8-sig')
            result = subprocess.run(
                ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(path)],
                capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr.decode('utf-8', 'replace'))
        return json.loads(result.stdout.decode('utf-8-sig').strip().splitlines()[-1])

    def test_all_failed_attempts_restore_single_values_once(self):
        result = self.run_spacing(r'''
$paragraph=New-TestParagraph ([single]17.5)
$entries=Get-SpacingSnapshot @($paragraph)
foreach ($step in @([single]0.5,[single]1,[single]1.5,[single]2)) {
    [void](Set-ReducedSpacing $entries $step)
}
$beforeRestore=[single]$paragraph.Format.SpaceAfter
[void](Restore-ParagraphSpacing $entries)
[void](Restore-ParagraphSpacing $entries)
[pscustomobject]@{
    BeforeRestore=$beforeRestore
    Restored=$paragraph.Format.SpaceAfter
    Writes=$paragraph.Format.Writes
    Values=$paragraph.Format.Values.ToArray()
    Changed=$entries[0].Changed
    OriginalType=$entries[0].Original.GetType().FullName
} | ConvertTo-Json -Depth 5 -Compress
''')
        self.assertEqual(result['OriginalType'], 'System.Single')
        self.assertAlmostEqual(result['BeforeRestore'], 15.5)
        self.assertAlmostEqual(result['Restored'], 17.5)
        self.assertEqual(result['Writes'], 5, 'second restore must be a no-op')
        self.assertEqual(result['Values'], [17, 16.5, 16, 15.5, 17.5])
        self.assertFalse(result['Changed'])

    def test_undefined_negative_and_nonfinite_values_are_never_written(self):
        result = self.run_spacing(r'''
$paragraphs=@(
    (New-TestParagraph ([single]9999999)),
    (New-TestParagraph ([single]-1)),
    (New-TestParagraph ([single]::NaN)),
    (New-TestParagraph ([single]::PositiveInfinity)),
    (New-TestParagraph ([single]::NegativeInfinity))
)
$entries=Get-SpacingSnapshot $paragraphs
foreach ($step in @([single]0.5,[single]1,[single]1.5,[single]2)) {
    [void](Set-ReducedSpacing $entries $step)
}
[void](Restore-ParagraphSpacing $entries)
[pscustomobject]@{
    Writes=@($paragraphs | ForEach-Object {$_.Format.Writes})
    Valid=@($entries | ForEach-Object {$_.Valid})
    Changed=@($entries | ForEach-Object {$_.Changed})
} | ConvertTo-Json -Depth 5 -Compress
''')
        self.assertEqual(result['Writes'], [0]*5)
        self.assertEqual(result['Valid'], [False]*5)
        self.assertEqual(result['Changed'], [False]*5)

    def test_zero_spacing_is_not_changed_or_restored(self):
        result = self.run_spacing(r'''
$paragraph=New-TestParagraph ([single]0)
$entries=Get-SpacingSnapshot @($paragraph)
[void](Set-ReducedSpacing $entries ([single]2))
[void](Restore-ParagraphSpacing $entries)
[pscustomobject]@{
    Writes=$paragraph.Format.Writes
    Spacing=$paragraph.Format.SpaceAfter
    Valid=$entries[0].Valid
    Changed=$entries[0].Changed
} | ConvertTo-Json -Depth 5 -Compress
''')
        self.assertEqual(result['Writes'], 0)
        self.assertEqual(result['Spacing'], 0)
        self.assertTrue(result['Valid'])
        self.assertFalse(result['Changed'])

    def test_reduction_stays_within_twenty_percent_and_restores_original(self):
        result = self.run_spacing(r'''
$paragraph=New-TestParagraph ([single]1.5)
$entries=Get-SpacingSnapshot @($paragraph)
[void](Set-ReducedSpacing $entries ([single]2))
$reduced=[single]$paragraph.Format.SpaceAfter
[void](Restore-ParagraphSpacing $entries)
[pscustomobject]@{
    Reduced=$reduced
    Restored=$paragraph.Format.SpaceAfter
    Writes=$paragraph.Format.Writes
} | ConvertTo-Json -Depth 5 -Compress
''')
        self.assertAlmostEqual(result['Reduced'], 1.2, places=5)
        self.assertEqual(result['Restored'], 1.5)
        self.assertEqual(result['Writes'], 2)


@unittest.skipUnless(os.environ.get('BOOK_RUN_OFFICE_TESTS') == '1',
                     'Set BOOK_RUN_OFFICE_TESTS=1 to run real Microsoft Word')
class NativeOfficeSpacingRollbackTests(unittest.TestCase):
    def test_unavoidable_page_break_enters_rollback_and_preserves_spacing(self):
        from docx import Document
        from docx.shared import Pt
        import book_layout as book
        from word_pagination import inspect_document
        with tempfile.TemporaryDirectory(prefix='native-spacing-rollback-') as directory:
            path = Path(directory)/'book.docx'
            doc, _ = book.new_doc()
            book.add_anchor(doc.add_paragraph('附录回退分支验证'), 'rollback')
            for i in range(4):
                paragraph = doc.add_paragraph('用于验证间距恢复的正文段落，不应改变字号或丢失文字。')
                paragraph.paragraph_format.space_after = Pt(17.5)
                if i == 0:
                    book.add_anchor(paragraph, 'rollback_apx_body')
            paragraph = doc.add_paragraph('篇末两行以内的测试文字。')
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.space_after = Pt(17.5)
            book.add_anchor(paragraph, 'rollback_apx_end')
            expected = [p.text for p in doc.paragraphs]
            doc.save(path)
            result = inspect_document(path, ['rollback'], engine='Word.Application')
            self.assertIn('rollback', result['spacingRollbacks'])
            saved = Document(path)
            self.assertEqual([p.text for p in saved.paragraphs], expected)
            self.assertTrue(all(p.paragraph_format.space_after.pt == 17.5
                                for p in saved.paragraphs[1:]))
