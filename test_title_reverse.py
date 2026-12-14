import unittest
from unittest.mock import patch
from docx.enum.section import WD_SECTION
import book_full as full
import book_layout as book
import test_volumes as fixtures


class TitleReverseTests(unittest.TestCase):
    setUp = fixtures.VolumeTests.setUp
    parse = fixtures.VolumeTests.parse

    def test_reverse_is_theme_colored_even_with_white_title_front(self):
        data = self.parse('### 第一章\n#### 文章\n正文。')
        with patch.object(full, 'TITLE_PAGE', True), patch.object(full, 'TITLE_PAGE_BG_FOLLOW_THEME', False):
            doc, anchors = full.build_document(data, {}, 3)
        reverse = doc.sections[1]
        self.assertEqual(reverse.start_type, WD_SECTION.NEW_PAGE)
        for header in (reverse.header, reverse.even_page_header):
            self.assertIn(str(book.BOOK_COLOR), header._element.xml)
            self.assertNotIn('PAGE', header._element.xml)
        self.assertEqual(doc.sections[2].start_type, WD_SECTION.NEW_PAGE)
        self.assertEqual(doc.sections[3].start_type, WD_SECTION.ODD_PAGE)

    def test_disabled_title_adds_no_reverse_section(self):
        data = self.parse('### 第一章\n#### 文章\n正文。')
        with patch.object(full, 'TITLE_PAGE', False):
            without, _ = full.build_document(data, {}, 3)
        with patch.object(full, 'TITLE_PAGE', True):
            with_title, _ = full.build_document(data, {}, 3)
        self.assertEqual(len(with_title.sections), len(without.sections)+2)
