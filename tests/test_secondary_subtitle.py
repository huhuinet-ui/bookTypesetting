import unittest
from docx.enum.text import WD_ALIGN_PARAGRAPH
import book_layout as book


class SecondarySubtitleTests(unittest.TestCase):
    def test_classification_in_prose_and_poetry(self):
        for poem in (False, True):
            items = book.classify(['##### 一级标题', '###### 二级标题', '正文'], poem=poem)
            self.assertEqual(items[:2], [('h', '一级标题'), ('h2', '二级标题')])

    def test_native_word_style_and_binding(self):
        doc, _ = book.new_doc()
        book.add_secondary_subtitle(doc.add_paragraph(), '二级标题')
        p = doc.paragraphs[-1]
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertTrue(p.paragraph_format.keep_with_next)
        self.assertTrue(p.paragraph_format.keep_together)
        self.assertEqual(p.runs[0].font.size.pt, 9)
        self.assertTrue(p.runs[0].bold)
        self.assertEqual(p.paragraph_format.space_before.pt, 6)
        self.assertEqual(p.paragraph_format.space_after.pt, 3)

    def test_poetry_secondary_title_does_not_start_new_poem(self):
        doc, _ = book.new_doc()
        book._render_poems(doc, [('h', '诗题'), ('poem', '诗句'), ('h2', '第二节'), ('poem', '诗句')])
        p = next(p for p in doc.paragraphs if p.text == '第二节')
        self.assertFalse(p.paragraph_format.page_break_before)
        self.assertTrue(p.paragraph_format.keep_with_next)
