from types import SimpleNamespace
import unittest
from docx.oxml.ns import qn
import book_layout as book
from word_toc_vertical import install_vertical_toc


class VerticalTocReferenceTests(unittest.TestCase):
    def test_opening_leaf_two_chapter_slots_and_horizontal_afterword(self):
        adapter=SimpleNamespace(book=book,build_body=lambda *a,**kw:None)
        install_vertical_toc(adapter,{'tocEntrySize':9.5,'chapterTocSize':10,'bookColor':'#583269'})
        doc,_=book.new_doc()
        chapters=[{'title':f'第{n}章 章节名称','articles':[{'title':f'文章{i}'} for i in range(count)]}
                  for n,count in zip('一二三四',[4,3,9,3])]
        adapter.build_toc(doc,chapters,{'after':145},pad=3,afterword=('后记 身后的光','after'))
        self.assertEqual(len(doc.sections),2)
        self.assertEqual(doc.sections[-1].left_margin,doc.sections[-1].right_margin)
        self.assertTrue(any(n.text=='目录' for n in doc.element.iter(qn('w:t'))))
        self.assertEqual(len(doc.tables),4)
        self.assertAlmostEqual(doc.tables[0].rows[0].height.mm,book.PAGE_H*.40,places=1)
        self.assertIsNotNone(doc.tables[1]._tbl.tblPr.find(qn('w:tblInd')))
        self.assertIn('后记 身后的光 / 145',[p.text for p in doc.paragraphs])
        self.assertFalse(any('后记' in cell.text for t in doc.tables for row in t.rows for cell in row.cells))
