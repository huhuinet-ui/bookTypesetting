import unittest
from unittest.mock import patch
from docx.oxml.ns import qn
import book_full as full


class PrefaceHeaderTests(unittest.TestCase):
    def test_preface_counts_silent_first_page_and_body_restarts(self):
        data = {'preface': '前言正文。', 'preface_title': '写在前面',
                'afterword': None, 'appendices': [],
                'chapters': [{'title': None, 'articles': [
                    {'title': '正文文章', 'author': '', 'items': [('p', '正文。')]}]}]}
        for title_page in (False, True):
            with self.subTest(title_page=title_page), patch.object(full, 'TITLE_PAGE', title_page):
                doc, _ = full.build_document(data, {}, 3)
                preface = doc.sections[2 if title_page else 0]
                self.assertTrue(preface.different_first_page_header_footer)
                self.assertEqual(preface._sectPr.find(qn('w:pgNumType')).get(qn('w:start')), '1')
                self.assertIn('写在前面', ''.join(p.text for p in preface.header.paragraphs))
                self.assertFalse(''.join(p.text for p in preface.first_page_header.paragraphs))
                toc = doc.sections[3 if title_page else 1]
                self.assertFalse(toc.different_first_page_header_footer)
                self.assertIsNone(toc._sectPr.find(qn('w:pgNumType')))
                body = doc.sections[-1]
                self.assertFalse(body.different_first_page_header_footer)
                self.assertEqual(body._sectPr.find(qn('w:pgNumType')).get(qn('w:start')), '1')
