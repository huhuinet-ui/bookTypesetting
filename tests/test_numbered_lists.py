import contextlib
import io
import json
import tempfile
import subprocess
import unittest
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from manuscript_lists import list_item
from word2md import convert
import book_layout as book


class NumberedListTests(unittest.TestCase):
    def test_ordered_and_bullet_markers_not_decimals(self):
        cases=['1.看评价','2. 不急着报名','6. 10分钟写作','· 想写作的人','•项目','3.14 是小数','-不是列表']
        self.assertEqual(list_item(cases[0])[1]['number'],1)
        self.assertEqual(list_item(cases[2])[1]['text'],'10分钟写作')
        self.assertEqual(list_item(cases[3]),('li','想写作的人'))
        self.assertIsNone(list_item(cases[5]));self.assertIsNone(list_item(cases[6]))
        source=(Path(__file__).resolve().parents[1]/'排版工具.html').read_text(encoding='utf-8')
        function=source[source.index('function manuscriptListItem('):source.index('function classify(')]
        result=subprocess.run(['node','-e',function+';console.log(JSON.stringify('+json.dumps(cases)+'.map(manuscriptListItem)));'],capture_output=True,check=True)
        actual=json.loads(result.stdout)
        self.assertEqual(actual,[list(list_item(line)) if list_item(line) else None for line in cases])

    def test_real_conversion_retains_auto_numbering_and_manual_bullets(self):
        with tempfile.TemporaryDirectory() as directory:
            source=Path(directory)/'source.docx';target=source.with_suffix('.md')
            doc=Document();doc.add_heading('文章',level=4)
            doc.add_paragraph('自动第一项',style='List Number')
            doc.add_paragraph('自动第二项',style='List Number')
            doc.add_paragraph('1.手动第一项');doc.add_paragraph('2. 手动第二项')
            doc.add_paragraph('· 项目内容');doc.save(source)
            with contextlib.redirect_stdout(io.StringIO()):convert(str(source),str(target))
            md=target.read_text(encoding='utf-8')
            for text in ['1. 自动第一项','2. 自动第二项','1. 手动第一项','2. 手动第二项','- 项目内容']:self.assertIn(text,md)
            self.assertNotIn('#####',md)
            items=book.parse_book(str(target))['chapters'][0]['articles'][0]['items']
            self.assertEqual([kind for kind,_ in items],['list','list','list','list','li'])

    def test_word_numbered_item_has_hanging_indent_and_compact_spacing(self):
        doc=Document();p=doc.add_paragraph()
        book.add_list_para(p,{'type':'number','number':12,'text':'编号项目正文','level':0})
        self.assertEqual(p.text,'12.\t编号项目正文')
        self.assertEqual(p.paragraph_format.first_line_indent.pt,-p.paragraph_format.left_indent.pt)
        self.assertEqual(p.paragraph_format.space_after.pt,book.LIST_AFTER)
        self.assertEqual(p.alignment,book.LEFT)
        self.assertTrue(p.paragraph_format.keep_together)
        self.assertTrue(p.paragraph_format.widow_control)
        self.assertFalse(p.paragraph_format.keep_with_next)
