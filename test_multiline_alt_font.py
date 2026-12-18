import io
import unittest
from unittest.mock import patch
from docx import Document
from docx.oxml.ns import qn
import book_layout as book


class MultilineAltFontTests(unittest.TestCase):
    def check(self, source, poem=False, each_line=True):
        doc=Document()
        with patch.object(book,'BODY_EACH_LINE',each_line), patch.object(book,'F_BODY','Arial'), patch.object(book,'F_BODY_ALT','Courier New'):
            items=book.classify(source.split('\n'),poem=poem)
            for kind,text in items:
                if kind=='stanza':continue
                self.assertIn(kind,('p','palt','poem'))
                book.add_body_para(doc.add_paragraph(),text,alt_open=kind=='palt')
        out=io.BytesIO();doc.save(out);out.seek(0)
        loaded=Document(out)
        font=lambda r:r._r.rPr.rFonts.get(qn('w:eastAsia'))
        alt=''.join(r.text for p in loaded.paragraphs for r in p.runs if font(r)=='Courier New').replace('\n','')
        normal=''.join(r.text for p in loaded.paragraphs for r in p.runs if font(r)=='Arial').replace('\n','')
        self.assertEqual(alt,'第一行第二行第三行')
        self.assertEqual(normal,'前文尾文后文')
        self.assertNotIn('{{',''.join(p.text for p in loaded.paragraphs))
        self.assertNotIn('}}',''.join(p.text for p in loaded.paragraphs))

    def test_inline_multiline_and_blank_lines(self):
        for each_line in (False,True):
            for poem in (False,True):
                for gap in ('\n','\n\n'):
                    with self.subTest(each_line=each_line,poem=poem,gap=gap):
                        self.check('前文{{第一行'+gap+'第二行'+gap+'第三行}}尾文\n后文',poem,each_line)

    def test_standalone_and_mixed_delimiters(self):
        for source in ('前文\n{{\n第一行\n第二行\n第三行\n}}\n尾文\n后文',
                       '前文\n{{\n第一行\n第二行\n第三行}}尾文\n后文',
                       '前文{{第一行\n第二行\n第三行\n}}\n尾文\n后文'):
            for poem in (False,True):
                with self.subTest(source=source,poem=poem):self.check(source,poem)
