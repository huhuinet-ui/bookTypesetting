import tempfile
import unittest
from pathlib import Path
import book_layout as book
import book_full as full


class AcknowledgmentTests(unittest.TestCase):
    def test_appendix_has_title_header_and_continuous_page_numbers(self):
        with tempfile.TemporaryDirectory() as directory:
            source=Path(directory)/'book.md'
            source.write_text('#### 文章\n正文。\n\n# 附录：写作计划\n附录正文。',encoding='utf-8')
            data=book.parse_book(str(source))
            doc,_=full.build_document(data,{},2)
            sections=[section for section in doc.sections if '附录：写作计划' in ''.join(p.text for p in section.header.paragraphs)]
            self.assertTrue(sections)
            from docx.oxml.ns import qn
            section=sections[-1]
            self.assertIsNone(section._sectPr.find(qn('w:pgNumType')))
            self.assertFalse(section.different_first_page_header_footer)
            self.assertIn('PAGE',''.join(t.text or '' for t in section.header._element.iter(qn('w:instrText'))))

    def test_acknowledgments_and_afterword_are_independent_and_in_contents(self):
        for level in range(1,5):
            with self.subTest(level=level),tempfile.TemporaryDirectory() as directory:
                source=Path(directory)/'book.md'
                source.write_text('#### 文章\n正文。\n\n'+'#'*level+' 致谢\n感谢家人。\n\n# 后记\n后记正文。',encoding='utf-8')
                data=book.parse_book(str(source))
                entries=book.endmatter_entries(data)
                self.assertEqual([entry['title'] for entry in entries],['致谢','后记'])
                self.assertIn('感谢家人',entries[0]['text'])
                self.assertNotIn('感谢家人',data['afterword'])
                doc,anchors=full.build_document(data,{entries[0]['key']:5,'__book_afterword__':6},2)
                texts=[p.text for p in doc.paragraphs]
                self.assertIn('致谢\t05',texts)
                self.assertIn('后记\t06',texts)
                self.assertIn('感谢家人。',texts)
                self.assertTrue(any('致谢' in ''.join(p.text for p in section.header.paragraphs) for section in doc.sections))

