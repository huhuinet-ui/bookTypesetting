"""Pipe tables shared by manuscript classification and editable Word rendering."""
import html
import math
import re


def cells(line):
    return [html.unescape(re.sub(r'<br\s*/?>','\n',cell.strip(),flags=re.I).replace(r'\|','|'))
            for cell in re.split(r'(?<!\\)\|',line.strip().strip('|'))]


def read_table(lines,start):
    if start+1>=len(lines) or '|' not in lines[start]:return None
    header=cells(lines[start]); divider=cells(lines[start+1])
    if len(header)!=len(divider) or not all(re.fullmatch(r':?-{3,}:?',cell) for cell in divider):return None
    rows=[header];end=start+2
    while end<len(lines) and lines[end].strip() and '|' in lines[end]:
        row=cells(lines[end])
        if len(row)>len(header):break
        rows.append(row+['']*(len(header)-len(row)));end+=1
    return {'rows':rows,'align':['center' if c.startswith(':') and c.endswith(':') else 'right' if c.endswith(':') else 'left' for c in divider]},end


def column_weights(rows):
    return [max(4,min(24,math.sqrt(max(len(str(row[i])) for row in rows) or 1)*3)) for i in range(len(rows[0]))]


def add_word_table(doc,data,book):
    from docx.shared import Pt,Mm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    rows=data['rows'];weights=column_weights(rows)
    section=doc.sections[-1]
    width=(section.page_width-section.left_margin-section.right_margin)/36000
    widths=[width*w/sum(weights) for w in weights]
    table=doc.add_table(rows=0,cols=len(weights));table.autofit=False
    table.style='Table Grid'
    for col,w in zip(table.columns,widths):col.width=Mm(w)
    for index,values in enumerate(rows):
        row=table.add_row();pr=row._tr.get_or_add_trPr()
        if index==0:pr.append(OxmlElement('w:tblHeader'))
        pr.append(OxmlElement('w:cantSplit'))
        for ci,(cell,text) in enumerate(zip(row.cells,values)):
            cell.width=Mm(widths[ci]);p=cell.paragraphs[0]
            align={'left':WD_ALIGN_PARAGRAPH.LEFT,'right':WD_ALIGN_PARAGRAPH.RIGHT,'center':WD_ALIGN_PARAGRAPH.CENTER}[data['align'][ci]]
            book.set_para(p,align,3,3,book.BODY_SIZE*1.4)
            book.add_body_para(p,text,size=book.BODY_SIZE)
            if index==0:
                for run in p.runs:run.bold=True
                shade=OxmlElement('w:shd');shade.set(qn('w:fill'),'F2F2F2');cell._tc.get_or_add_tcPr().append(shade)
    gap=doc.add_paragraph();book.set_para(gap,book.LEFT,0,6,1)
    return table
