import contextlib
import io
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Cm

from word2md import convert, paragraph_is_quote


class WordQuoteConversionTests(unittest.TestCase):
    def convert_document(self, doc, **kwargs):
        work = Path(__file__).resolve().parents[1] / 'tmp' / 'quote-tests'
        work.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=work) as directory:
            source = Path(directory) / 'input.docx'
            output = Path(directory) / 'output.md'
            doc.save(source)
            with contextlib.redirect_stdout(io.StringIO()):
                convert(str(source), str(output), **kwargs)
            return output.read_text(encoding='utf-8')

    def test_custom_chinese_quote_style_preserves_paragraphs_and_emphasis(self):
        doc = Document()
        style = doc.styles.add_style('引用段落', WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles['Normal']
        para = doc.add_paragraph('罗马书8:1：“如今，', style)
        para.add_run('那些在基督耶稣里的').bold = True
        para.add_run('就不定罪了。”')
        para = doc.add_paragraph('以赛亚书43:1—4说，', style)
        para.add_run('你不要害怕！').italic = True
        doc.add_paragraph('接下来是普通正文。')
        self.assertEqual(self.convert_document(doc),
                         '> 罗马书8:1：“如今，**那些在基督耶稣里的**就不定罪了。”\n\n'
                         '> 以赛亚书43:1—4说，*你不要害怕！*\n\n接下来是普通正文。\n')

    def test_standard_english_styles_and_derived_quote(self):
        doc = Document()
        for name in ('Quote', 'Intense Quote'):
            para = doc.add_paragraph('引用内容。', name)
            self.assertTrue(paragraph_is_quote(para))
        derived = doc.styles.add_style('经文摘录', WD_STYLE_TYPE.PARAGRAPH)
        derived.base_style = doc.styles['Quote']
        para = doc.add_paragraph('派生样式引用。', derived)
        self.assertTrue(paragraph_is_quote(para))
        text = self.convert_document(doc)
        self.assertTrue(all(p.startswith('> ') for p in text.strip().split('\n\n')))
        self.assertIn('派生样式引用。', text)

    def test_quotes_do_not_depend_on_indentation_or_quotation_marks(self):
        doc = Document()
        para = doc.add_paragraph('“普通正文中的引号。”')
        para.paragraph_format.left_indent = Cm(1)
        custom = doc.styles.add_style('引用说明', WD_STYLE_TYPE.PARAGRAPH)
        doc.add_paragraph('名称含引用但不是引用样式。', custom)
        doc.add_paragraph('普通正文。')
        self.assertEqual(self.convert_document(doc),
                         '“普通正文中的引号。”\n\n名称含引用但不是引用样式。\n\n普通正文。\n')

    def test_bibliography_and_note_styles_are_not_quotes_even_if_based_on_quote(self):
        doc = Document()
        for name in ('参考文献', 'Footnote Text', 'Endnote Text'):
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = doc.styles['Quote']
            para = doc.add_paragraph('资料内容。', style)
            self.assertFalse(paragraph_is_quote(para))
        self.assertNotIn('> ', self.convert_document(doc))

    def test_manual_breaks_and_blank_lines_stay_inside_quote(self):
        doc = Document()
        doc.styles['Quote'].font.italic = False
        doc.add_paragraph('第一行。\n第二行。\n\n第三段。', 'Quote')
        doc.add_paragraph('另一个引用段落。', 'Quote')
        self.assertEqual(self.convert_document(doc),
                         '> 第一行。\\\n> 第二行。\n>\n> 第三段。\n\n> 另一个引用段落。\n')

    def test_quote_style_wins_over_number_bracket_and_appendix_heuristics(self):
        doc = Document()
        doc.styles['Quote'].font.italic = False
        for text in ('1. 带编号的引文。', '【引用原文】', '附录'):
            doc.add_paragraph(text, 'Quote')
        self.assertEqual(self.convert_document(doc, bracket_subtitle=True),
                         '> 1. 带编号的引文。\n\n> 【引用原文】\n\n> 附录\n')

    def test_explicit_heading_still_wins_over_quote_base_style(self):
        doc = Document()
        doc.styles['Heading 4'].base_style = doc.styles['Quote']
        doc.add_paragraph('文章标题', 'Heading 4')
        self.assertEqual(self.convert_document(doc), '#### 文章标题\n')
