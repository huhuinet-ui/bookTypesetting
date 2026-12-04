import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from PIL import Image
from docx.oxml.ns import qn
import book_layout as book
from word_chapters import install_chapters


class FootprintChapterTests(unittest.TestCase):
    def test_native_chapter_keeps_editable_text_and_independent_artwork(self):
        with tempfile.TemporaryDirectory() as directory:
            image=Path(directory)/'footprint.png'
            Image.new('RGBA',(100,120),(0,0,0,0)).save(image)
            with patch.object(book,'add_chapter_page'),patch.object(book,'add_page_background'),patch.object(book,'add_volume_background',create=True):
                adapter=SimpleNamespace(book=book,build_body=lambda *args:None)
                install_chapters(adapter,{'chapterStyle':'版式六：脚印线描+竖排引言','chapter4TitleSize':22,'chapter5TitleSize':40},[str(image)])
                doc,_=book.new_doc()
                book.add_chapter_page(doc,'第一章 人生足迹','向前走。')
                nodes=list(doc.element.iter(qn('w:t')))
                self.assertTrue(any('人生足迹' in (node.text or '') for node in nodes))
                name=next(node for node in nodes if '人生足迹' in (node.text or ''))
                self.assertEqual(name.getparent().find(qn('w:rPr')).find(qn('w:sz')).get(qn('w:val')),'44')
                self.assertEqual(len(list(doc.element.iter('{urn:schemas-microsoft-com:vml}imagedata'))),1)
