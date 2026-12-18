import io
import unittest
from unittest.mock import patch
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
import book_layout as book


class PoemStyleTests(unittest.TestCase):
    def render(self, items, style='版式二'):
        doc=Document()
        with patch.object(book,'POEM_STYLE',style):
            book._render_poems(doc,items)
        stream=io.BytesIO();doc.save(stream);stream.seek(0)
        return Document(stream).paragraphs

    def test_four_line_groups_and_exact_spacing_survive_save(self):
        lines=self.render([('poem', '诗句%d'%i) for i in range(10)])
        self.assertEqual(len(lines),10)
        for i,p in enumerate(lines):
            self.assertEqual(p.alignment,WD_ALIGN_PARAGRAPH.LEFT)
            self.assertEqual(p.paragraph_format.line_spacing.pt,20)
            self.assertEqual(p.paragraph_format.line_spacing_rule,WD_LINE_SPACING.EXACTLY)
            self.assertEqual(p.paragraph_format.space_before.pt,20 if i in (4,8) else 0)
            self.assertEqual(p._p.pPr.find(qn('w:snapToGrid')).get(qn('w:val')),'0')

    def test_source_blank_lines_do_not_reset_four_line_count(self):
        items=[('poem','甲')]*4+[('stanza',None)]*2+[('poem','乙')]*2+[('stanza',None)]+[('poem','丙')]*5
        lines=self.render(items)
        self.assertEqual([i for i,p in enumerate(lines) if p.paragraph_format.space_before.pt], [4,8])
        items=[]
        for i in range(12):
            items.extend([('poem','诗句%d'%i),('stanza',None)])
        self.assertEqual([i for i,p in enumerate(self.render(items)) if p.paragraph_format.space_before.pt], [4,8])

    def test_new_poem_resets_count_and_original_style_is_preserved(self):
        items=[('poem','甲')]*4+[('h','新诗')]+[('poem','乙')]
        self.assertEqual(self.render(items)[-1].paragraph_format.space_before.pt,0)
        p=self.render([('poem','诗句')], '版式一')[0]
        self.assertEqual(p.alignment,WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(p.paragraph_format.line_spacing.pt,book.POEM_LINE)
