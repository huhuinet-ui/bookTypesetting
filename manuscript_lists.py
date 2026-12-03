"""Recognize manuscript list markers without mistaking decimals for numbering."""
import re


def list_item(line):
    level=len(re.match(r'^\s*',line)[0].replace('\t','  '))//2
    text=line.strip()
    match=re.match(r'^(\d{1,4})([.．、)])\s*(\S.*)$',text)
    if match and not (match[2] in '.．' and match.start(3)==len(match[1])+1 and re.match(r'^\d',match[3])):
        return 'list',{'type':'number','number':int(match[1]),'text':match[3],'level':level}
    match=re.match(r'^(?:[-+*]\s+|[·•●▪‣]\s*)(\S.*)$',text)
    if match:
        return ('list',{'type':'bullet','text':match[1],'level':level}) if level else ('li',match[1])
    return None


def word_list_marker(paragraph,counters):
    from docx.oxml.ns import qn
    prop=paragraph._p.find('./'+qn('w:pPr')+'/'+qn('w:numPr'))
    style=paragraph.style
    seen=set()
    while prop is None and style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        prop=style.element.find('./'+qn('w:pPr')+'/'+qn('w:numPr'))
        style=style.base_style
    if prop is None:return None
    num=prop.find(qn('w:numId'));lev=prop.find(qn('w:ilvl'))
    if num is None or num.get(qn('w:val'))=='0':return None
    number_id=num.get(qn('w:val'));level=int(lev.get(qn('w:val'))) if lev is not None else 0
    root=paragraph.part.numbering_part.element
    definition=next((n for n in root.findall(qn('w:num')) if n.get(qn('w:numId'))==number_id),None)
    if definition is None:return None
    abstract_id=definition.find(qn('w:abstractNumId')).get(qn('w:val'))
    abstract=next((n for n in root.findall(qn('w:abstractNum')) if n.get(qn('w:abstractNumId'))==abstract_id),None)
    if abstract is None:return None
    rule=next((n for n in abstract.findall(qn('w:lvl')) if n.get(qn('w:ilvl'))==str(level)),None)
    override=next((n for n in definition.findall(qn('w:lvlOverride')) if n.get(qn('w:ilvl'))==str(level)),None)
    if override is not None and override.find(qn('w:lvl')) is not None:rule=override.find(qn('w:lvl'))
    if rule is None:return None
    fmt=rule.find(qn('w:numFmt'));fmt=fmt.get(qn('w:val')) if fmt is not None else 'decimal'
    if fmt=='bullet':return '  '*level+'- '
    if fmt=='none':return None
    start=rule.find(qn('w:start'));start=int(start.get(qn('w:val'))) if start is not None else 1
    if override is not None and override.find(qn('w:startOverride')) is not None:start=int(override.find(qn('w:startOverride')).get(qn('w:val')))
    key=(number_id,level);current=counters.get(key,start-1)+1;counters[key]=current
    for other in list(counters):
        if other[0]==number_id and other[1]>level:del counters[other]
    return '  '*level+str(current)+'. '
