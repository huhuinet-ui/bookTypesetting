"""Editable cloud-and-frame title leaf, positioned relative to finished paper."""
import html
import math
import os
import re
from docx.oxml import parse_xml


def title_lines(title, custom=''):
    if custom.strip():
        return [line.strip() for line in custom.splitlines() if line.strip()]
    parts=re.findall(r'[^，,：:；;！？!?]+[，,：:；;！？!?]?', str(title)) or [str(title)]
    return [part[i:i+8] for part in parts for i in range(0,len(part),8)]


def add_reference_title_page(book, doc, title, author, size, text):
    p=doc.add_paragraph()
    p.paragraph_format.space_after=book.Pt(0)
    p.paragraph_format.line_spacing=book.Pt(1)
    W,H=book.PAGE_W*72/25.4,book.PAGE_H*72/25.4
    off=book.page_inset()*72/25.4
    font=book.TITLE_PAGE_REFERENCE_FONT
    color=str(book.TITLE_PAGE_COLOR or '20251C').lstrip('#')
    counter=[0]
    def shape(x,y,w,h,fill=None,content='',font_size=12,oval=False,path=None,stroke=None,bold=False,align='left',tracking=0,line_height=1.4):
        counter[0]+=1
        tag='shape' if path else 'oval' if oval else 'rect'
        attrs=f'fillcolor="#{fill}"' if fill else 'filled="f"'
        attrs+=f' strokecolor="#{stroke}" strokeweight="1.2pt"' if stroke else ' stroked="f"'
        if path:attrs+=f' coordsize="1000,400" path="{path}"'
        xml=f'<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"><v:{tag} id="title_reference_{counter[0]}" style="position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;z-index:{-10 if counter[0]==1 else 1}" {attrs}>'
        if content:
            lines=[]
            for line in content.split('\n'):
                lines.append(f'<w:p><w:pPr><w:jc w:val="{align}"/><w:spacing w:before="0" w:after="0" w:line="{round(font_size*line_height*20)}" w:lineRule="exact"/><w:snapToGrid w:val="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="{html.escape(font,quote=True)}" w:hAnsi="{html.escape(font,quote=True)}" w:eastAsia="{html.escape(font,quote=True)}"/><w:sz w:val="{max(2,round(font_size*2))}"/><w:color w:val="{color}"/><w:spacing w:val="{round(tracking*20)}"/>{"<w:b/>" if bold else ""}</w:rPr><w:t xml:space="preserve">{html.escape(line)}</w:t></w:r></w:p>')
            top=max(0,(h-len(lines)*font_size*1.4)/2) if oval else 0
            xml+=f'<v:textbox inset="0,{top}pt,0,0"><w:txbxContent>{"".join(lines)}</w:txbxContent></v:textbox>'
        xml+=f'</v:{tag}></w:pict>'
        p.add_run()._r.append(parse_xml(xml))
    items=book.classify((text or '').splitlines(),base_dir=os.path.dirname(os.path.abspath(book.SRC)))
    paragraphs=[str(v.get('text','')) if isinstance(v,dict) else str(v) for k,v in items if k!='img']
    note='\n'.join(paragraphs)
    images=[v for k,v in items if k=='img']
    def append_images(left,top,width,height):
        from PIL import Image
        for index,(path,caption) in enumerate(images):
            source,iw,ih=book.word_image_details(path)
            available=max(1,H*height/max(1,len(images))-(10 if caption else 0))
            scale=min(W*width/iw,available/ih)
            rid,_=doc.part.get_or_add_image(source)
            x=off+W*left;y=off+H*(top+index*height/max(1,len(images)))
            xml=f'<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:rect id="title_reference_image_{index}" style="position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{iw*scale}pt;height:{ih*scale}pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" filled="f" stroked="f"><v:imagedata r:id="{rid}"/></v:rect></w:pict>'
            p.add_run()._r.append(parse_xml(xml))
            if caption:shape(x,y+ih*scale,W*width,10,content=caption,font_size=7,align='center')
    if book.TITLE_PAGE_STYLE.startswith('版式三'):
        font=book.TITLE_PAGE_POSTER_FONT
        color=book.TITLE_PAGE_POSTER_COLOR.lstrip('#')
        for x,y,w,h in [(0,0,W,.35),(0,H-.35,W,.35),(0,0,.35,H),(W-.35,0,.35,H)]:
            shape(off+x,off+y,w,h,fill='AAAAAA')
        lines=title_lines(title,book.TITLE_PAGE_REFERENCE_LINES)
        scale=min(1,H*.19/(book.TITLE_PAGE_POSTER_SIZE*1.1*(1+max(0,len(lines)-1)*.72)))
        y=H*.23
        for i,line in enumerate(lines):
            fs=max(1,min(book.TITLE_PAGE_POSTER_SIZE*(.72 if i else 1)*scale,math.floor(W*.58*.96/max(1,len(line))*2)/2))
            shape(off+W*.21,off+y,W*.58,fs*1.4,content=line,font_size=fs,bold=True,align='center',line_height=1.1)
            y+=fs*1.1
        font=book.F_BODY
        chars=max([len(line) for line in note.splitlines()] or [1])
        fs=max(1,min(12.5,W*.72/(max(1,chars)*1.3),H*.24/max(1,len(note.splitlines()))/1.6))
        if note:shape(off+W*.14,off+H*.435,W*.72,H*.24,content=note,font_size=fs,align='center',tracking=fs*.3,line_height=1.6)
        if author:shape(off+W*.15,off+H*.86,W*.70,H*.06,content=author,font_size=min(10.5,W*.70/max(1,len(author))),align='center')
        append_images(.35,.68,.30,.16)
        return
    margin=book.PRINT_MARGIN_MM*72/25.4
    shape(margin,margin,W+2*(off-margin),H+2*(off-margin),fill=book.TITLE_PAGE_REFERENCE_BG.lstrip('#'))
    for x,y,w,h in [(.30,.19,.36,0),(.66,.19,0,.13),(.66,.51,0,.21),(.30,.58,0,.14),(.30,.72,.36,0)]:
        shape(off+x*W,off+y*H,max(.9,w*W),max(.9,h*H),fill='FFFFFF')
    cloud='m 75,310 c 5,300,0,210,70,185 c 60,105,145,60,210,85 c 250,0,365,0,420,70 c 490,30,575,65,590,130 c 670,100,740,140,750,195 c 850,155,955,205,930,285 c 1000,320,965,390,885,370 c 650,400,280,370,75,310 x e'
    for x,y,w,h in [(.72,.16,.23,.065),(.25,.45,.09,.038),(0,.85,.08,.055)]:
        shape(off+x*W,off+y*H,w*W,h*H,fill='F8FBF9',path=cloud)
    bird='m 0,220 c 150,90,320,90,500,260 c 660,60,840,60,1000,200 e'
    for x,y in [(.69,.40),(.24,.535)]:shape(off+x*W,off+y*H,.045*W,.015*H,path=bird,stroke='FFFFFF')
    lines=title_lines(title,book.TITLE_PAGE_REFERENCE_LINES)
    pitch=min(H*.085,H*.30/max(1,len(lines)))
    for i,line in enumerate(lines):
        indent=[0,.14,.10][i%3]*W
        width=W*.50-indent
        fitted=max(1,min(float(size),pitch/1.5,math.floor(width*.94/max(1,len(line))*2)/2))
        shape(off+W*.26+indent,off+H*.27+i*pitch,width,pitch*1.15,content=line,font_size=fitted)
    if author.strip():
        name=re.sub(r'[/／\s]*著$','',author.strip())
        diameter=W*.10
        fs=min(10,diameter/max(3,len(name))/1.1)
        shape(off+W*.43,off+H*.69,diameter,diameter,fill='FFEB00',oval=True)
        shape(off+W*.43,off+H*.69+(diameter-fs*2.8)/2,diameter,fs*2.8,content=name+'\n著',font_size=fs,bold=True,align='center')
    if text:
        # Keep all optional text and images, but fit them to the reserved note area.
        width,height=W*.36,H*.16
        estimate=sum(max(1,math.ceil(len(line)/max(1,width/(book.BODY_SIZE*1.3)))) for line in note.splitlines())
        fs=max(1,min(book.BODY_SIZE*1.3,height/max(1,estimate)/1.4))
        if note:shape(off+W*.46,off+H*.79,width,height,content=note,font_size=fs,align='center')
        append_images(.08,.69,.20,.10)
