import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import book_layout as book
import book_full as full


class ChapterSummaryTests(unittest.TestCase):
    def test_single_hash_summary_keeps_body_and_next_chapter(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'book.md'
            source.write_text('### 第一章\n#### 文章\n正文。\n# 本章小结\n小结第一段。\n\n###### 小结中的标题\n小结第二段。\n### 第二章\n#### 下一篇\n正文。', encoding='utf-8')
            data = book.parse_book(str(source))
        self.assertEqual(len(data['chapters']), 2)
        summary = data['chapters'][0]['summaries'][0]
        self.assertIn('小结第一段。', summary['text'])
        self.assertIn('小结第二段。', summary['text'])
        self.assertEqual(data['chapters'][1]['title'], '第二章')

    def test_summary_uses_front_style_and_never_enters_toc(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'book.md'
            source.write_text('### 第一章 生活\n#### 一篇文章\n正文。\n#### 本章小结\n小结内容。\n### 第二章 成长\n#### 下一篇\n正文。', encoding='utf-8')
            data = book.parse_book(str(source))
        self.assertEqual(len(data['chapters'][0]['articles']), 1)
        self.assertEqual(data['chapters'][0]['summaries'][0]['title'], '本章小结')
        with patch.object(full, 'TITLE_PAGE', False):
            doc, anchors = full.build_document(data, {}, 3)
        self.assertFalse(any(title == '本章小结' for _, title in anchors))
        headings = [p for p in doc.paragraphs if p.text == '本章小结']
        self.assertEqual(len(headings), 1)
        self.assertEqual(headings[0].runs[0].font.size.pt, book.FRONT_SIZE)
        self.assertIn('小结内容。', '\n'.join(p.text for p in doc.paragraphs))
