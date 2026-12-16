import unittest
from unittest.mock import patch
import book_full as full
import book_layout as book


class AppendixArticleLabelTests(unittest.TestCase):
    def data(self):
        article=lambda title:{'title':title,'author':'','items':[('p','正文内容。')]}
        return {'chapters':[{'title':None,'articles':[article('正文文章')]}],
                'preface':None,'afterword':None,
                'appendices':[{'title':'附录：写作计划','text':'','intro':'','articles':[dict(article('练习一'),toc_key='appendix-article')]}]}

    def test_only_appendix_article_has_label_before_its_title(self):
        doc,_=full.build_document(self.data(),{'appendix-article':5},2)
        texts=[p.text for p in doc.paragraphs]
        self.assertEqual(texts.count('【附录】'),1)
        self.assertEqual(texts[texts.index('练习一')-1],'【附录】')
        label=next(p for p in doc.paragraphs if p.text=='【附录】')
        self.assertEqual(label.runs[0].font.size.pt,18)
        self.assertEqual(label.runs[0].font.color.rgb,book.BOOK_COLOR)
        self.assertTrue(label.paragraph_format.keep_with_next)
        self.assertFalse(any('【附录】' in text and '\t' in text for text in texts))

    def test_switch_hides_label_without_changing_article_title(self):
        with patch.object(book,'APPENDIX_LABEL_ON',False):
            doc,_=full.build_document(self.data(),{},2)
        texts=[p.text for p in doc.paragraphs]
        self.assertNotIn('【附录】',texts)
        self.assertIn('练习一',texts)
