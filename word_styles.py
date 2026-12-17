"""Additional browser-selected Word styles, installed per worker process."""
from docx.shared import Mm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def install_styles(full, params, artwork):
    book = full.book
    toc_style=str(params.get('tocStyle',''))
    illustrated='年轮枝叶' in toc_style or toc_style=='版式三'
    vertical='竖排章节' in toc_style or toc_style=='版式四'
    if not params.get('chapterStyle', '版式一').startswith('版式一'):
        from word_chapters import install_chapters
        install_chapters(full, params, artwork)

    if not illustrated and not vertical:
        def build_toc(doc, chapters, page_map, pad=None, preface_title=None, afterword=None, appendices=None, endmatter_order=None, endmatter_articles=None):
            marker_index=0
            def mark(paragraph,kind):
                nonlocal marker_index
                if params.get('toc1AutoCompact',True) is not False:
                    book.add_anchor(paragraph,'toc1_'+kind+'_'+str(marker_index))
                    marker_index+=1
            # Match the browser's dedicated reference-TOC page margins.
            section=doc.sections[-1]
            section.top_margin=Mm((book.PAGE_H+2*book.page_inset())*.185)
            section.bottom_margin=Mm((book.PAGE_H+2*book.page_inset())*.15)
            section.left_margin=Mm((book.PAGE_W+2*book.page_inset())*107.7/484.724)
            section.right_margin=Mm((book.PAGE_W+2*book.page_inset())*(484.724-389.7)/484.724)
            width=(book.PAGE_W+2*book.page_inset())*(389.7-107.7)/484.724
            scale=(book.PAGE_W+2*book.page_inset())/(484.724*25.4/72)
            row_size=float(params.get("tocEntrySize", 10))
            chapter_size=float(params.get("chapterTocSize", 14))
            row_pitch=max(row_size*1.1, max(20*scale, row_size*1.3)*max(1,min(3,float(params.get("entrySpacing",1.2))))/1.2)
            page_shift=max(0,min(20,float(params.get("toc2PageShiftLeft",8))))
            title_size=float(params.get("tocTitleSize", 12))
            # Two explicit compact paragraphs avoid Word expanding a soft line break
            # with inherited paragraph-mark formatting or document-grid settings.
            title=doc.add_paragraph()
            english_line=doc.add_paragraph()
            for paragraph, size, after in ((title,title_size,0),(english_line,9.13*scale,42*scale)):
                paragraph.alignment=WD_ALIGN_PARAGRAPH.RIGHT
                pf=paragraph.paragraph_format
                pf.space_before=Pt(0);pf.space_after=Pt(after)
                pf.line_spacing=Pt(max(13*scale,size*1.2));pf.keep_with_next=True
                ppr=paragraph._p.get_or_add_pPr()
                snap=OxmlElement('w:snapToGrid');snap.set(qn('w:val'),'0');ppr.append(snap)
                # Format the paragraph mark too, so no larger Normal font sets its height.
                rpr=OxmlElement('w:rPr')
                sz=OxmlElement('w:sz');sz.set(qn('w:val'),str(round(size*2)));rpr.append(sz)
                ppr.append(rpr)
            full.toc.R(title, full.TOC_TITLE, title_size, bold=False)
            english=english_line.add_run('Content');english.font.name='Times New Roman'
            english.font.size=Pt(9.13*scale)
            last_volume = None
            endmatter=[{'title':title,'articles':(endmatter_articles or {}).get(key,[]),'toc_key':key} for title,key in (endmatter_order if endmatter_order is not None else ([afterword] if afterword else [])+(appendices or []))]
            for chapter in list(chapters)+endmatter:
                volume = chapter.get('volume')
                if volume and volume is not last_volume:
                    p=doc.add_paragraph();pf=p.paragraph_format
                    mark(p,'row')
                    pf.space_before=Pt(24*scale);pf.space_after=Pt(14*scale)
                    pf.line_spacing=Pt(23*scale);pf.keep_with_next=True
                    # Word stores font sizes in half-points; use the closest to 12.4 pt.
                    volume_size=round(12.4*2)/2
                    if volume['number']: full.toc.R(p,volume['number'],volume_size,bold=True)
                    if volume['title']: full.toc.R(p,('  ' if volume['number'] else '')+volume['title'],volume_size,bold=True)
                    border=OxmlElement('w:pBdr');bottom=OxmlElement('w:bottom')
                    for key,value in [('val','single'),('sz','5'),('space','6'),('color',str(params.get('bookColor','#DEB887')).lstrip('#'))]:
                        bottom.set(qn('w:'+key),value)
                    border.append(bottom);p._p.get_or_add_pPr().append(border)
                last_volume=volume
                indent_pt=10*scale if volume else 0
                if chapter['title'] is not None:
                    p=doc.add_paragraph();pf=p.paragraph_format
                    pf.space_before=Pt(max(0,min(100,float(params.get("toc1ChapterBefore",20*scale)))));pf.space_after=Pt(max(0,min(100,float(params.get("toc1ChapterAfter",17*scale)))));pf.line_spacing=Pt(max(19*scale, chapter_size*1.3))
                    pf.keep_with_next=True
                    pf.left_indent=Pt(indent_pt)
                    mark(p,'gap')
                    pf.keep_together=True
                    is_afterword=chapter.get('toc_key')=='__book_afterword__' or chapter['title'].startswith('致谢')
                    heading_size=row_size if is_afterword else chapter_size
                    if is_afterword:
                        book.R(p, chapter['title'], cn=book.F_BODY, size=heading_size, bold=True)
                    else:
                        full.toc.R(p, chapter['title'], heading_size, bold=full.CHAPTER_TOC_BOLD)
                    if 'toc_key' in chapter:
                        pf.keep_with_next=bool(chapter['articles']);pf.keep_together=True
                        pf.tab_stops.add_tab_stop(Mm(width-page_shift),WD_TAB_ALIGNMENT.RIGHT)
                        number=page_map.get(chapter['toc_key'])
                        full.toc.R(p,'\t'+(str(number).zfill(max(1,int(pad if pad is not None else params.get('pad',3)))) if number else ''),heading_size*.877)
                if not chapter['articles']: continue
                show_sequence=bool(params.get("tocShowSequence",False))
                table=doc.add_table(rows=0,cols=3 if show_sequence else 2);table.autofit=False
                sequence_mm=23*scale*25.4/72
                row_width=width-indent_pt*25.4/72-page_shift
                title_ratio=max(.30,min(.90,float(params.get("tocTitleWidthPercent",90))/100))
                meta_width=row_width*(1-title_ratio)
                widths=[sequence_mm,row_width-sequence_mm-meta_width,meta_width] if show_sequence else [row_width-meta_width,meta_width]
                for column,w in zip(table.columns,widths):column.width=Mm(w)
                props=table._tbl.tblPr
                table_width=props.find(qn("w:tblW"));table_width.set(qn("w:type"),"dxa");table_width.set(qn("w:w"),str(round(row_width*72/25.4*20)))
                if indent_pt:
                    indent=OxmlElement('w:tblInd');indent.set(qn('w:w'),str(round(indent_pt*20)));indent.set(qn('w:type'),'dxa');props.append(indent)
                borders=OxmlElement('w:tblBorders')
                for edge in ('top','left','bottom','right','insideH','insideV'):
                    element=OxmlElement('w:'+edge);element.set(qn('w:val'),'nil');borders.append(element)
                props.append(borders)
                margins=OxmlElement('w:tblCellMar')
                for edge,value in [('top',0),('bottom',0),('left',0),('right',0)]:
                    element=OxmlElement('w:'+edge);element.set(qn('w:w'),str(value));element.set(qn('w:type'),'dxa');margins.append(element)
                props.append(margins)
                for index, article in enumerate(chapter['articles'],1):
                    row=table.add_row()
                    cant=OxmlElement('w:cantSplit');row._tr.get_or_add_trPr().append(cant)
                    for cell,w in zip(row.cells,widths):
                        cell.width=Mm(w)
                        paragraph=cell.paragraphs[0];pf=paragraph.paragraph_format
                        pf.space_before=Pt(0);pf.space_after=Pt(0);pf.line_spacing=Pt(row_pitch)
                        snap=OxmlElement('w:snapToGrid');snap.set(qn('w:val'),'0');paragraph._p.get_or_add_pPr().append(snap)
                    paragraphs=[cell.paragraphs[0] for cell in row.cells]
                    if show_sequence:
                        seq,titlep,meta=paragraphs
                        run=seq.add_run(f'{index:02d}');run.font.name='Times New Roman'
                        run.font.size=Pt(9*scale);run.bold=True;run.italic=True
                    else:
                        titlep,meta=paragraphs
                    mark(titlep,'row')
                    full.toc.R(titlep,article['title'],row_size)
                    # Leave the same 8 pt breathing room as the preview's flex gap.
                    titlep.paragraph_format.right_indent=Pt(max(0,min(30,float(params.get("tocTitleMetaGap",8)))))
                    meta.alignment=WD_ALIGN_PARAGRAPH.RIGHT
                    page=page_map.get(article.get('toc_key',article['title']))
                    number=str(page).zfill(max(1,int(pad if pad is not None else params.get('pad',3)))) if page else ''
                    author=article.get('author') or ''
                    if author:
                        run=meta.add_run(author+' / ');run.font.size=Pt(row_size)
                        run.font.name=book.F_AUTHOR
                        run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),book.F_AUTHOR)
                    run=meta.add_run(number);run.font.name='Times New Roman';run.font.size=Pt(row_size*.877)
        full.build_toc=build_toc
        original_body=full.build_body
        def body_with_margins(doc, chapters, first_sec, *args, **kwargs):
            # add_section inherits TOC margins; restore normal body geometry.
            first_sec.top_margin=Mm(book.M_TOP+book.page_inset())
            first_sec.bottom_margin=Mm(book.M_BOT+book.page_inset())
            first_sec.left_margin=Mm(book.M_LEFT+book.page_inset())
            first_sec.right_margin=Mm(book.M_RIGHT+book.page_inset())
            return original_body(doc,chapters,first_sec,*args,**kwargs)
        full.build_body=body_with_margins

    if illustrated:
        from word_toc_illustrated import install_illustrated_toc
        install_illustrated_toc(full, params)

    if vertical:
        from word_toc_vertical import install_vertical_toc
        install_vertical_toc(full, params)
