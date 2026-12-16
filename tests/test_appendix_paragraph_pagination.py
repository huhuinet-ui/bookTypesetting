import unittest
import book_layout as book


class AppendixParagraphPaginationTests(unittest.TestCase):
    def test_only_appendix_has_optimization_bookmarks(self):
        from docx.oxml.ns import qn
        for appendix in (False, True):
            doc, _ = book.new_doc()
            book.build_article(doc, {'title':'测试文章','author':'','items':[('p','正文内容。')],
                                    'appendix_article':appendix}, True, anchor='article')
            names=[n.get(qn('w:name')) for n in doc.element.iter(qn('w:bookmarkStart'))]
            self.assertEqual('article_apx_body' in names, appendix)
            self.assertEqual('article_apx_end' in names, appendix)

    def test_short_paragraph_is_kept_together(self):
        doc, _ = book.new_doc()
        p = doc.add_paragraph()
        book.protect_appendix_paragraph(p, '挺好的，停下游戏，留一首歌的时间；去景点的路上，留一杯咖啡的时间；行程中，我也可以留一晚的时间，一个人去体味别处的人潮烟火，这促成了最后一晚我的个人行。')
        self.assertTrue(p.paragraph_format.keep_together)
        self.assertTrue(p.paragraph_format.widow_control)
        self.assertFalse(p.paragraph_format.keep_with_next)

    def test_long_paragraph_can_cross_pages(self):
        doc, _ = book.new_doc()
        p = doc.add_paragraph()
        book.protect_appendix_paragraph(p, '长段落文字。'*200)
        self.assertFalse(p.paragraph_format.keep_together)
        self.assertTrue(p.paragraph_format.widow_control)
