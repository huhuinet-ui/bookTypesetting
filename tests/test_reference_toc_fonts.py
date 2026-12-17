import io
import unittest
from unittest.mock import patch
from types import SimpleNamespace
from docx import Document
from docx.shared import Pt
import book_layout as book
from word_styles import install_styles


class ReferenceTocFontTests(unittest.TestCase):
    def test_auto_compaction_marks_only_toc_rows_and_can_be_disabled(self):
        def run(p,text,size,bold=False):
            r=p.add_run(text);r.font.size=Pt(size);return r
        for enabled in (True,False):
            full=SimpleNamespace(book=book,TOC_TITLE='目录',CHAPTER_TOC_BOLD=True,
                build_body=lambda *a,**k:None,toc=SimpleNamespace(R=run))
            install_styles(full,{'tocStyle':'版式一：分章序号+作者页码','toc1AutoCompact':enabled},[])
            doc=Document()
            full.build_toc(doc,[{'title':'章节','articles':[{'title':'文章','author':''}]}],{'文章':1})
            xml=doc._element.xml
            self.assertEqual('toc1_gap_' in xml,enabled)
            self.assertEqual('toc1_row_' in xml,enabled)
            self.assertEqual([p.text for p in doc.paragraphs if p.text=='章节'],['章节'])

    def test_chapter_spacing_is_editable_in_actual_points_including_zero(self):
        def run(p,text,size,bold=False):
            r=p.add_run(text);r.font.size=Pt(size);return r
        for before,after in [(0,0),(6,12),(19.4,16.4)]:
            full=SimpleNamespace(book=book,TOC_TITLE='目录',CHAPTER_TOC_BOLD=True,
                build_body=lambda *a,**k:None,toc=SimpleNamespace(R=run))
            install_styles(full,{'tocStyle':'版式一：分章序号+作者页码',
                'toc1ChapterBefore':before,'toc1ChapterAfter':after},[])
            doc=Document()
            full.build_toc(doc,[{'title':'章节','articles':[{'title':'文章','author':''}]}],{'文章':1})
            data=io.BytesIO();doc.save(data);data.seek(0)
            chapter=next(p for p in Document(data).paragraphs if p.text=='章节')
            self.assertAlmostEqual(chapter.paragraph_format.space_before.pt,before)
            self.assertAlmostEqual(chapter.paragraph_format.space_after.pt,after)

    def test_renumbered_word_layout_dispatch(self):
        for label,kind in [('版式一：分章序号+作者页码','reference'),('版式二：年轮枝叶+右侧层级目录','illustrated'),('版式三：竖排章节+标题页码','vertical')]:
            full=SimpleNamespace(book=book,build_body=lambda *a,**k:None)
            with patch('word_toc_illustrated.install_illustrated_toc') as illustrated, patch('word_toc_vertical.install_vertical_toc') as vertical:
                install_styles(full,{'tocStyle':label},[])
                self.assertEqual(illustrated.called,kind=='illustrated')
                self.assertEqual(vertical.called,kind=='vertical')
                self.assertEqual(hasattr(full,'build_toc'),kind=='reference')

    def test_entry_spacing_changes_all_cells_and_legacy_style_migrates(self):
        def run(p,text,size,bold=False):
            r=p.add_run(text);r.font.size=Pt(size);return r
        heights=[]
        for spacing in (1,1.2,2):
            full=SimpleNamespace(book=book,TOC_TITLE='目录',CHAPTER_TOC_BOLD=True,
                build_body=lambda *a,**k:None,toc=SimpleNamespace(R=run))
            install_styles(full,{'tocStyle':'版式一：简洁目录','entrySpacing':spacing,'tocEntrySize':9.5},[])
            doc=Document()
            full.build_toc(doc,[{'title':None,'articles':[{'title':'长文章标题测试','author':'作者'}]}],{'长文章标题测试':12})
            pitches=[c.paragraphs[0].paragraph_format.line_spacing.pt for c in doc.tables[0].rows[0].cells]
            self.assertEqual(len(set(pitches)),1)
            heights.append(pitches[0])
        self.assertLess(heights[0],heights[1])
        self.assertLess(heights[1],heights[2])
        self.assertAlmostEqual(heights[2]/heights[1],2/1.2,places=2)

    def test_custom_sizes_survive_word_save_and_line_height_grows(self):
        def run(p,text,size,bold=False):
            r=p.add_run(text);r.font.size=Pt(size);r.bold=bold;return r
        for chapter_size,entry_size in ((12,10.5),(24,20)):
            full=SimpleNamespace(book=book,TOC_TITLE='目录',CHAPTER_TOC_BOLD=True,
                build_body=lambda *a,**k:None,toc=SimpleNamespace(R=run))
            params={'tocStyle':'版式二','chapterStyle':'版式一',
                    'chapterTocSize':chapter_size,'tocEntrySize':entry_size,'tocTitleSize':chapter_size+6}
            install_styles(full,params,[])
            doc=Document()
            full.build_toc(doc,[{'title':'章节','articles':[{'title':'文章','author':'作者'}]}],{'文章':12})
            data=io.BytesIO();doc.save(data);data.seek(0);loaded=Document(data)
            heading=next(p for p in loaded.paragraphs if p.text=='目录')
            self.assertEqual(heading.runs[0].font.size.pt,chapter_size+6)
            self.assertGreaterEqual(heading.paragraph_format.line_spacing.pt,(chapter_size+6)*1.2-.1)
            chapter=next(p for p in loaded.paragraphs if p.text=='章节')
            self.assertEqual(chapter.runs[0].font.size.pt,chapter_size)
            self.assertGreaterEqual(chapter.paragraph_format.line_spacing.pt,chapter_size*1.3-.1)
            titlep=loaded.tables[0].cell(0,0).paragraphs[0]
            self.assertEqual(titlep.runs[0].font.size.pt,entry_size)
            self.assertGreaterEqual(titlep.paragraph_format.line_spacing.pt,entry_size*1.3-.1)
