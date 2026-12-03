import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from word2md import convert
from markdown_tables import read_table
import book_layout as book
import book_full as full


class MarkdownTableTests(unittest.TestCase):
    def test_conversion_keeps_document_order_and_cell_content(self):
        with tempfile.TemporaryDirectory() as directory:
            source=Path(directory)/'source.docx';target=Path(directory)/'source.md'
            doc=Document();doc.add_heading('附录：计划',level=1);doc.add_paragraph('表格之前')
            table=doc.add_table(rows=2,cols=3)
            for cell,text in zip(table.rows[0].cells,['天数','任务','完成']):cell.text=text
            table.cell(1,0).text='第1天'
            table.cell(1,1).text='含 | 和 & 的任务\n第二行'
            table.cell(1,1).paragraphs[0].runs[0].bold=True
            doc.add_paragraph('表格之后');doc.save(source)
            with contextlib.redirect_stdout(io.StringIO()):convert(str(source),str(target))
            md=target.read_text(encoding='utf-8')
            self.assertLess(md.index('表格之前'),md.index('| 天数'))
            self.assertLess(md.index('| 第1天'),md.index('表格之后'))
            data=book.parse_book(str(target));entry=book.endmatter_entries(data)[0]
            items=book.classify(entry['text'].split('\n'))
            parsed=next(value for kind,value in items if kind=='table')
            self.assertEqual(parsed['rows'][1][2],'')
            self.assertIn('| 和 &',parsed['rows'][1][1])
            self.assertIn('\n',parsed['rows'][1][1])
            result,_=full.build_document(data,{},2)
            output=next(table for table in result.tables if table.cell(0,0).text=='天数')
            self.assertEqual(output.cell(1,1).text,'含 | 和 & 的任务\n第二行')
            self.assertIsNotNone(output.rows[0]._tr.find('.//'+qn('w:tblHeader')))
            self.assertIsNotNone(output.rows[1]._tr.find('.//'+qn('w:cantSplit')))

    def test_manual_markdown_alignment_and_short_rows(self):
        parsed,end=read_table(['| 一 | 二 |','| :--- | ---: |','| x |','','后文'],0)
        self.assertEqual(parsed['align'],['left','right'])
        self.assertEqual(parsed['rows'][1],['x','']);self.assertEqual(end,3)
        self.assertIsNone(read_table(['普通 | 文字','没有分隔行'],0))
