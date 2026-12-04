from types import SimpleNamespace
import unittest
from docx.oxml.ns import qn
import book_full as full
import book_layout as book
from word_styles import install_styles


class AppendixTocLevelTests(unittest.TestCase):
    def test_appendix_matches_chapter_font_size_in_all_toc_styles(self):
        for style in ['版式一','版式二','版式三','版式四']:
            with self.subTest(style=style):
                adapter=SimpleNamespace(book=book,toc=full.toc,build_toc=full.build_toc,build_body=full.build_body,
                    TOC_TITLE='目录',CHAPTER_TOC_SIZE=14,CHAPTER_TOC_BOLD=True,ARTICLE_INDENT_PT=24)
                install_styles(adapter,{'tocStyle':style,'chapterStyle':'版式一','chapterTocSize':14,'tocEntrySize':10},[])
                doc,_=book.new_doc()
                adapter.build_toc(doc,[{'title':'第一章 起点','articles':[]}],{'第一章 起点':1,'__book_appendix_0__':9},pad=2,
                                  appendices=[('附录：写作计划','__book_appendix_0__')])
                nodes=list(doc.element.iter(qn('w:t')))
                paragraphs=list(doc.element.iter(qn('w:p')))
                text=lambda p:''.join(t.text or '' for t in p.iter(qn('w:t'))).replace('\n','')
                appendix=next(p for p in paragraphs if text(p).startswith('附录：写作计划'))
                chapter=next(p for p in paragraphs if text(p).startswith('第一章 起点') or text(p)=='起点')
                size=lambda p:p.find('.//'+qn('w:sz')).get(qn('w:val'))
                self.assertEqual(size(appendix),size(chapter))
                self.assertIn('09',''.join(t.text or '' for t in nodes))
