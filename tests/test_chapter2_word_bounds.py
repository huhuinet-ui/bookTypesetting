import re
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from PIL import Image
import book_layout as book
from word_chapters import install_chapters


class ChapterTwoBoundsTests(unittest.TestCase):
    def test_artwork_object_stays_inside_trim_even_with_opaque_old_asset(self):
        with tempfile.TemporaryDirectory() as directory:
            image = Path(directory) / 'art.png'
            Image.new('RGB', (800, 1100), 'black').save(image)
            for width, height, inset in [(140, 200, 13), (92, 126, 13), (148, 210, 0)]:
                with self.subTest(width=width, height=height), patch.object(book, 'PAGE_W', width), patch.object(book, 'PAGE_H', height), patch.object(book, 'page_inset', return_value=inset), patch.object(book, 'add_chapter_page'), patch.object(book, 'add_page_background'), patch.object(book, 'add_volume_background', create=True):
                    adapter = SimpleNamespace(book=book, build_body=lambda *args: None)
                    install_chapters(adapter, {'chapterStyle': '版式二'}, [str(image)])
                    doc, _ = book.new_doc()
                    book.add_chapter_page(doc, '第一章 测试')
                    decoration = next(el for el in doc.element.iter('{urn:schemas-microsoft-com:vml}rect') if el.find('{urn:schemas-microsoft-com:vml}imagedata') is not None)
                    values = dict(re.findall(r'(margin-left|margin-top|width|height):([\d.]+)pt', decoration.get('style')))
                    mm = {key: float(value) * 25.4 / 72 for key, value in values.items()}
                    self.assertAlmostEqual(mm['margin-left'], inset + 2)
                    self.assertAlmostEqual(mm['margin-top'], inset + 2)
                    self.assertAlmostEqual(mm['margin-left'] + mm['width'], inset + width - 2)
                    self.assertAlmostEqual(mm['margin-top'] + mm['height'], inset + height - 2)
