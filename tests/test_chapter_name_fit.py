from types import SimpleNamespace
from unittest.mock import patch
import unittest
from docx.oxml.ns import qn
import book_layout as book
from word_chapters import install_chapters


class ChapterNameFitTests(unittest.TestCase):
    def test_all_five_styles_use_measured_size_and_keep_title_editable(self):
        name='这是一段非常长而且需要自动缩小字号的章节名称'
        for style in ['版式三：玫瑰','版式四：纸飞机','版式五：指纹树','版式六：脚印','版式七：蝴蝶']:
            with self.subTest(style=style),patch.object(book,'TITLE_FIT_PLAN',{('chapter',name):10.5}),patch.object(book,'add_chapter_page'),patch.object(book,'add_page_background'),patch.object(book,'add_volume_background',create=True):
                full=SimpleNamespace(book=book,build_body=lambda *a:None)
                install_chapters(full,{'chapterStyle':style},[])
                doc,_=book.new_doc();book.add_chapter_page(doc,'第一章 '+name,'引言内容。')
                title=next(t for t in doc.element.iter(qn('w:t')) if t.text==name)
                properties=title.getparent().find(qn('w:rPr'))
                self.assertEqual(properties.find(qn('w:sz')).get(qn('w:val')),'21')
                self.assertIsNotNone(properties.find(qn('w:u')))
                self.assertTrue(any('引言内容' in (t.text or '') for t in doc.element.iter(qn('w:t'))))

    def test_fallback_never_enlarges_short_title_and_shrinks_long_cjk_title(self):
        from word_chapters import fit_chapter_name
        with patch.object(book,'TITLE_FIT_PLAN',{}):
            self.assertEqual(fit_chapter_name(book,'童年',21,240),21)
            size=fit_chapter_name(book,'长'*30,21,240)
            self.assertLess(size,21)
            self.assertLessEqual(size*30,240*.96)
