import unittest
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import book_layout as book


class MarkdownQuoteTests(unittest.TestCase):
    def test_cross_line_bold_and_literal_trailing_slash(self):
        self.assertEqual(book.classify(['> **第一行', '> 第二行**', '', '后文。']),
                         [('quote', '**第一行\n第二行**'), ('p', '后文。')])
        self.assertEqual(book.classify(['> 保留末尾反斜杠\\']), [('quote', '保留末尾反斜杠\\')])

    def test_quote_paragraphs_and_manual_line_breaks(self):
        lines = ['普通正文。', '', '> 第一段**强调**。\\', '> 同段第二行。', '',
                 '> 第二段引用。', '>', '> 1. 引用中的编号不应变为普通列表。', '', '后文。']
        for poem in (False, True):
            items = book.classify(lines, poem=poem)
            quotes = [text for kind, text in items if kind == 'quote']
            self.assertEqual(quotes, ['第一段**强调**。\n同段第二行。', '第二段引用。',
                                      '1. 引用中的编号不应变为普通列表。'])
            self.assertFalse(any(kind in ('list', 'li') for kind, _ in items))

    def test_normal_quoted_sentence_is_not_a_quote_block(self):
        self.assertEqual(book.classify(['他说：“正常引号不改变段落类型。”']),
                         [('p', '他说：“正常引号不改变段落类型。”')])

    def test_editable_word_quote_has_indent_border_and_inline_emphasis(self):
        doc, _ = book.new_doc()
        p = doc.add_paragraph()
        book.add_quote_para(p, '罗马书8:1：**强调**与*斜体*。')
        self.assertEqual(p.style.name, 'Quote')
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertEqual(p.paragraph_format.first_line_indent.pt, 0)
        self.assertAlmostEqual(p.paragraph_format.left_indent.pt, book.BODY_SIZE*2)
        rule = p._p.pPr.find(qn('w:pBdr')).find(qn('w:left'))
        self.assertEqual(rule.get(qn('w:color')), 'E7E6E6')
        self.assertEqual(rule.get(qn('w:sz')), '12')
        self.assertEqual(p.text, '罗马书8:1：强调与斜体。')
        self.assertTrue(any(r.italic for r in p.runs))

    def test_quotes_work_in_articles_front_matter_and_poetry(self):
        for mode in ('article', 'front', 'poem'):
            with self.subTest(mode=mode):
                doc, _ = book.new_doc()
                if mode == 'front':
                    book.add_front_page(doc, '前言', '> 引用内容。')
                else:
                    book.build_article(doc, {'title':'测试文章', 'author':'',
                                            'poem':mode=='poem', 'items':[('quote', '引用内容。')]}, True)
                p = next(p for p in doc.paragraphs if p.text == '引用内容。')
                self.assertEqual(p.style.name, 'Quote')
                self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.LEFT)
