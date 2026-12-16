import unittest
from unittest.mock import patch
from docx import Document
import book_layout as book
import book_full as full
from title_reference import title_lines


class ReferenceTitlePageTests(unittest.TestCase):
    def test_auto_and_custom_title_lines(self):
        self.assertEqual(title_lines('四十岁，普通如我，这样走来。'), ['四十岁，','普通如我，','这样走来。'])
        self.assertEqual(title_lines('原书名','第一行\n\n第二行'), ['第一行','第二行'])
        self.assertTrue(all(len(line)<=8 for line in title_lines('这是一个没有标点的很长的书籍名称')))

    def test_word_text_remains_editable_with_vector_decorations(self):
        doc=Document()
        with patch.object(book,'TITLE_PAGE_STYLE','版式二：云朵白框手写书名'):
            book.add_title_page(doc,'四十岁，普通如我，这样走来。','翁冬冬',text='短寄语\n2025年')
        xml=doc._element.xml
        texts=doc._element.xpath('.//w:txbxContent//w:t/text()')
        self.assertEqual(texts,['四十岁，','普通如我，','这样走来。','翁冬冬','著','短寄语','2025年'])
        self.assertIn('fillcolor="#EEEEFF"',xml)
        self.assertIn('mso-position-horizontal-relative:page',xml)
        self.assertNotIn('imagedata',xml)

    def test_background_stays_out_of_reverse_and_preface_headers(self):
        data={'preface':'前言内容','preface_title':'自序','afterword':None,'appendices':[],
              'chapters':[{'title':None,'articles':[{'title':'正文文章','author':'','items':[('p','正文内容')]}]}]}
        with patch.object(book,'TITLE_PAGE_STYLE','版式二：云朵白框手写书名'), patch.object(full,'TITLE_PAGE',True):
            doc,_=full.build_document(data,{},3)
        for section in doc.sections:
            for header in (section.header,section.even_page_header,section.first_page_header):
                self.assertNotIn('title_reference',header._element.xml)
        self.assertEqual(doc._element.xml.count('id="title_reference_1"'),1)

    def test_poster_uses_subtitle_tracking_and_bottom_author(self):
        doc=Document()
        with patch.object(book,'TITLE_PAGE_STYLE','版式三：白底大字副标题'):
            book.add_title_page(doc,'在写作中，一次次抵达自己','文叨叨 / 主编',text='2024向心写作营学员文集')
        texts=doc._element.xpath('.//w:txbxContent//w:t/text()')
        self.assertEqual(texts,['在写作中，','一次次抵达自己','2024向心写作营学员文集','文叨叨 / 主编'])
        self.assertNotIn('fillcolor="#EEEEFF"',doc._element.xml)
        self.assertIn('fillcolor="#AAAAAA"',doc._element.xml)
        self.assertIn('w:b',doc._element.xml)
        self.assertIn('w:spacing w:val="',doc._element.xml)


if __name__=='__main__':
    unittest.main()
