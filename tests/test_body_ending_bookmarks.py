import unittest
from unittest.mock import patch
from docx.oxml.ns import qn
import book_layout as book


class BodyEndingBookmarkTests(unittest.TestCase):
    def make(self,**kwargs):
        art={'title':'测试文章','author':'','items':[('p','第一段正文。'),('p','最后一段正文。')]}
        art.update(kwargs)
        doc,_=book.new_doc()
        book.build_article(doc,art,True,anchor='article')
        names=[n.get(qn('w:name')) for n in doc.element.iter(qn('w:bookmarkStart'))]
        return doc,names

    def test_body_is_marked_without_affecting_text_or_spacing(self):
        doc,names=self.make()
        for name in ('article_bdy_start','article_bdy_end','article_bdy_p_0','article_bdy_p_1'):
            self.assertIn(name,names)
        p=next(p for p in doc.paragraphs if p.text=='最后一段正文。')
        self.assertEqual(p.paragraph_format.space_after.pt,book.BODY_AFTER)

    def test_appendices_keep_their_existing_separate_rules(self):
        _,names=self.make(appendix_article=True)
        self.assertIn('article_apx_body',names)
        self.assertFalse(any('_bdy_' in n for n in names))

    def test_disabling_widow_control_disables_body_optimization(self):
        with patch.object(book,'WIDOW_CONTROL',False):
            _,names=self.make()
        self.assertFalse(any('_bdy_' in n for n in names))

    def test_signature_endings_are_not_reformatted_as_prose(self):
        _,names=self.make(items=[('p','正文。'),('signature','作者\n2026年12月')])
        self.assertFalse(any('_bdy_' in n for n in names))
