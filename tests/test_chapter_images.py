import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from PIL import Image
from docx.oxml.ns import qn
import book_layout as book


class ChapterImageTests(unittest.TestCase):
    def test_title_page_text_alignment_options(self):
        for align in [book.LEFT,book.CENTER,book.RIGHT]:
            with self.subTest(align=align),patch.object(book,'TITLE_PAGE_ALIGN',align):
                doc,_=book.new_doc()
                book.add_title_page(doc,'书名',author='作者',text='献词正文')
                for paragraph in doc.paragraphs:
                    if paragraph.text in ['书名','作者','献词正文']:
                        self.assertEqual(paragraph.alignment,align)

    def test_title_page_image_is_centered_and_preserves_text(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory)
            Image.new('RGB',(400,800),'white').save(root/'title.png')
            with patch.object(book,'SRC',str(root/'book.md')):
                doc,_=book.new_doc()
                book.add_title_page(doc,'书名',text='献给家人\n\n![扉页说明](title.png)\n\n写在最后')
            picture=next(p for p in doc.paragraphs if list(p._p.iter(qn('pic:pic'))))
            self.assertEqual(picture.alignment,book.CENTER)
            shape=next(shape for shape in doc.inline_shapes if list(shape._inline.iter(qn('pic:pic'))))
            self.assertAlmostEqual(shape.height/shape.width,2,places=3)
            text=''.join(t.text or '' for t in doc.element.iter(qn('w:t')))
            for phrase in ['书名','献给家人','扉页说明','写在最后']:self.assertIn(phrase,text)
            self.assertNotIn('title.png',text)

    def test_image_on_chapter_page_is_centered_and_not_literal_intro(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory)
            Image.new('RGB',(800,400),'white').save(root/'chapter.png')
            with patch.object(book,'SRC',str(root/'book.md')):
                doc,_=book.new_doc()
                book.add_chapter_page(doc,'第一章','章节引言\n\n![章节图片](chapter.png)')
            pictures=[shape for shape in doc.inline_shapes if list(shape._inline.iter(qn('pic:pic')))]
            self.assertEqual(len(pictures),1)
            picture=next(p for p in doc.paragraphs if list(p._p.iter(qn('pic:pic'))))
            self.assertEqual(picture.alignment,book.CENTER)
            self.assertAlmostEqual(pictures[0].width/pictures[0].height,2,places=3)
            text=''.join(t.text or '' for t in doc.element.iter(qn('w:t')))
            self.assertIn('章节引言',text)
            self.assertIn('章节图片',text)
            self.assertNotIn('chapter.png',text)
