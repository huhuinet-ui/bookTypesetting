"""Reference contents: vertical chapter labels and inline title / page entries."""
import math
import re
import html
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn


def split_chapter_title(title):
    match = re.match(r'^(第[一二三四五六七八九十百零〇两\d]+章|[一二三四五六七八九十百零〇两\d]+[、.．])\s*(.*)$', title or '')
    return (match.group(1), match.group(2)) if match else ('', title or '')


def article_chunks(articles, width_mm, height_mm, size):
    capacity = max(3, math.floor((height_mm*.40-10)/(size*2.05*25.4/72)))
    chars = max(8, math.floor((width_mm-56)/(size*25.4/72)))
    chunks, chunk, used = [], [], 0
    for article in articles:
        cost = max(1, math.ceil((len(article['title'])+7)/chars))
        if chunk and used+cost > capacity:
            chunks.append(chunk); chunk, used = [], 0
        chunk.append(article); used += cost
    return chunks+[chunk] if chunk or not chunks else chunks


def install_vertical_toc(full, params):
    book = full.book

    def build_toc(doc, chapters, page_map, pad=None, preface_title=None, afterword=None, appendices=None, endmatter_order=None, endmatter_articles=None):
        sec = doc.sections[-1]
        offset = book.page_inset()
        sec.page_width=Mm(book.PAGE_W+2*offset);sec.page_height=Mm(book.PAGE_H+2*offset)
        # Reference opening leaf: a small vertical theme-colored contents tab.
        cover=doc.add_paragraph()
        x=(offset+book.PAGE_W*.77)*72/25.4;y=(offset+book.PAGE_H*.20)*72/25.4
        width=max(6,book.PAGE_W*.033)*72/25.4;height=max(15,book.PAGE_H*.085)*72/25.4
        color=str(params.get('bookColor','#DEB887')).lstrip('#')
        title=html.escape(str(params.get('tocTitle','目录')))
        size_tag=float(params.get('tocTitleSize',12))
        cover.add_run()._r.append(parse_xml(f'''<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"><v:rect style="position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{width}pt;height:{height}pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" fillcolor="#{color}" stroked="f"><v:textbox style="layout-flow:vertical-ideographic" inset="1pt,3pt,1pt,3pt"><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia="{html.escape(book.F_TOC if hasattr(book,'F_TOC') else book.F_TITLE,quote=True)}"/><w:color w:val="FFFFFF"/><w:sz w:val="{round(size_tag*2)}"/></w:rPr><w:t>{title}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect><v:rect style="position:absolute;margin-left:{x}pt;margin-top:{y-5}pt;width:{width}pt;height:2pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" fillcolor="#{color}" stroked="f"/></w:pict>'''))
        sec=book.add_book_section(doc,WD_SECTION.NEW_PAGE)
        for node in list(sec._sectPr.findall(qn('w:pgNumType'))):sec._sectPr.remove(node)
        book.clear_header(sec)
        sec.top_margin=Mm(offset+book.PAGE_H*.18);sec.bottom_margin=Mm(offset+book.PAGE_H*.05)
        # Equal section margins prevent document-wide mirrored margins from
        # reversing this deliberately asymmetric, fixed-width contents layout.
        sec.left_margin=sec.right_margin=Mm(offset+book.PAGE_W*.17)
        size=float(params.get('tocEntrySize',8)); chapter_size=float(params.get('chapterTocSize',9.5))
        digits=max(1,int(pad if pad is not None else params.get('pad',3)))
        last_volume=None
        endmatter=[{'title':title,'articles':(endmatter_articles or {}).get(key,[]),'toc_key':key} for title,key in (endmatter_order if endmatter_order is not None else ([afterword] if afterword else [])+(appendices or []))]
        closing=[c for c in endmatter if c['toc_key']==(afterword[1] if afterword else '__book_afterword__') or c['title'].startswith('致谢')]
        endmatter=[c for c in endmatter if c not in closing]
        for chapter_index, chapter in enumerate(list(chapters)+endmatter):
            shift = book.PAGE_W*.13 if chapter_index % 2 else 0
            if chapter_index and chapter_index % 2 == 0:
                start = doc.add_paragraph()
                start.paragraph_format.page_break_before = True
                start.paragraph_format.keep_with_next = True
                start.paragraph_format.space_before = Pt(0)
                start.paragraph_format.space_after = Pt(0)
                start.paragraph_format.line_spacing = Pt(1)
            volume=chapter.get('volume')
            if volume and volume is not last_volume:
                p=doc.add_paragraph();p.paragraph_format.space_after=Pt(18);p.paragraph_format.keep_with_next=True
                number=page_map.get(volume['label'])
                label=volume['label']+(' / '+str(number).zfill(digits) if number else '')
                book.R(p,label,cn=book.F_CHAPTER_TITLE,size=chapter_size+2)
            last_volume=volume
            sequence,name=split_chapter_title(chapter.get('title'))
            for chunk in article_chunks(chapter['articles'],book.PAGE_W-shift,book.PAGE_H,size):
                table=doc.add_table(rows=1,cols=4);table.autofit=False
                widths=(book.PAGE_W*.04,book.PAGE_W*.04,book.PAGE_W*.10,book.PAGE_W*.58-shift)
                props=table._tbl.tblPr
                total=props.find(qn('w:tblW'));total.set(qn('w:type'),'dxa');total.set(qn('w:w'),str(round((book.PAGE_W*.76-shift)*72/25.4*20)))
                if shift:
                    indent=OxmlElement('w:tblInd');indent.set(qn('w:type'),'dxa');indent.set(qn('w:w'),str(round(shift*72/25.4*20)));props.append(indent)
                for col,w in zip(table.columns,widths):col.width=Mm(w)
                margins=OxmlElement('w:tblCellMar')
                for side in ('top','left','bottom','right'):
                    item=OxmlElement('w:'+side);item.set(qn('w:w'),'0');item.set(qn('w:type'),'dxa');margins.append(item)
                props.append(margins)
                borders=OxmlElement('w:tblBorders')
                for side in ('top','left','bottom','right','insideH','insideV'):
                    item=OxmlElement('w:'+side);item.set(qn('w:val'),'nil');borders.append(item)
                props.append(borders)
                row=table.rows[0]
                if chapter_index%2==0:
                    row.height=Mm(book.PAGE_H*.40);row.height_rule=WD_ROW_HEIGHT_RULE.AT_LEAST
                row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
                for cell,w in zip(row.cells,widths):cell.width=Mm(w)
                for cell,text,gray in ((row.cells[0],name,False),(row.cells[1],sequence,True)):
                    p=cell.paragraphs[0];p.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before=Mm(0 if gray else 5);p.paragraph_format.space_after=Pt(0)
                    p.paragraph_format.line_spacing=Pt(chapter_size*1.4)
                    p.paragraph_format.keep_together=True
                    label=('─\n'+'\n'.join(text)+'\n─') if gray and text else '\n'.join(text)
                    is_afterword=(chapter.get('toc_key')=='__book_afterword__' or (chapter.get('title') or '').startswith('致谢')) and not gray
                    book.R(p,label,cn=book.F_BODY if is_afterword else book.F_CHAPTER_TITLE,size=size if is_afterword else chapter_size,bold=is_afterword,color=RGBColor.from_string('777080') if gray else book.BLACK)
                cell=row.cells[3]
                if 'toc_key' in chapter:
                    p=cell.paragraphs[0];p.alignment=WD_ALIGN_PARAGRAPH.RIGHT
                    p.paragraph_format.space_before=Mm(5)
                    p.paragraph_format.space_after=Pt(0)
                    p.paragraph_format.line_spacing=Pt(size*1.5)
                    number=page_map.get(chapter['toc_key'])
                    book.R(p,str(number).zfill(digits) if number else '',size=size,af='Times New Roman')
                for index,article in enumerate(chunk):
                    p=cell.paragraphs[0] if index==0 and 'toc_key' not in chapter else cell.add_paragraph()
                    p.paragraph_format.space_before=Mm(10 if index==0 else 0);p.paragraph_format.space_after=Pt(size*.55)
                    p.paragraph_format.line_spacing=Pt(size*1.5);p.paragraph_format.keep_together=True
                    book.R(p,article['title'],cn=book.F_BODY,size=size)
                    number=page_map.get(article.get('toc_key',article['title']))
                    book.R(p,' / '+(str(number).zfill(digits) if number else ''),size=size,af='Times New Roman')
                gap=doc.add_paragraph();gap.paragraph_format.space_after=Pt(0);gap.paragraph_format.line_spacing=Pt(1)
        for item in closing:
            p=doc.add_paragraph();p.paragraph_format.left_indent=Mm(book.PAGE_W*.28)
            p.paragraph_format.space_before=Mm(12);p.paragraph_format.keep_together=True
            number=page_map.get(item['toc_key'])
            book.R(p,item['title']+' / '+(str(number).zfill(digits) if number else ''),cn=book.F_BODY,size=size,bold=True)
    full.build_toc=build_toc
    original=full.build_body
    def body(doc,chapters,first_sec,*args,**kwargs):
        first_sec.top_margin=Mm(book.M_TOP+book.page_inset());first_sec.bottom_margin=Mm(book.M_BOT+book.page_inset())
        first_sec.left_margin=Mm(book.M_LEFT+book.page_inset());first_sec.right_margin=Mm(book.M_RIGHT+book.page_inset())
        return original(doc,chapters,first_sec,*args,**kwargs)
    full.build_body=body
