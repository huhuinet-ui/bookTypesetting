# -*- coding: utf-8 -*-
"""把 Word(.docx) 转成 .md（供 book_layout.py / book_full.py 排版用）。

用法：python word2md.py "学员.docx" [输出.md]

转换规则：
- 按 Word 标题样式识别结构：标题3→### 章节、标题4→#### 文章、标题5→##### 小节
- 「自序/前言/序」这类标题4 → # 前言
- 正文加粗片段 → **文字**，保留直接加粗及字符/段落样式继承的加粗
- 正文斜体片段 → *文字*
- Word「引用 / 明显引用 / 引用段落 / Quote / Intense Quote」及其派生段落样式 → > 引用，保留段落和行内强调
- 图片自动提取到「图/」子文件夹，生成 ![图注](图/imgN.png)
- 图注：支持跳过图片后的空段落、同段说明及“图片说明：/图注：/图1：”等写法；下一段若为「图：xxx」「图1-1：xxx」或 Word 题注样式，自动取为图注
  （带编号的「图1-1：xxx」整行保留，含编号）
- 普通正文的整段加粗保留为 **文字**，不凭加粗猜文章标题；
- Word 自动编号和手动数字编号转为有序列表；项目符号转为无序列表，
  不再把短编号项猜成小节标题。
- 可选开关（默认关闭）：整段被【】包起来的行→去掉【】。既处理普通正文段（转成 ##### 小标题），
  也处理带标题样式的段（如「标题5」的【xxx】→ ##### xxx，只去括号、层级不变）。
  打开方式：把 BRACKET_AS_SUBTITLE 改成 True，或命令行加 --bracket-subtitle
"""
import io, os, re, sys
if (getattr(sys.stdout, "encoding", "") or "").lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

from docx import Document
from docx.oxml.ns import qn
from docx.text.run import Run
from docx.text.paragraph import Paragraph
from docx.table import Table

PREFACE_KEYS = ("自序", "前言", "前沿", "序言", "代序", "写在前面")
IMG_EXT = {"jpeg": "jpg", "jpe": "jpg"}

# 开关：把「整段被【】包起来」的行识别成正文小标题（输出 #####，去掉【】）。默认关闭。
# 打开方式：改成 True，或运行时加命令行参数 --bracket-subtitle。
BRACKET_AS_SUBTITLE = False
BRACKET_SUB_RE = re.compile(r"^【\s*(.+?)\s*】$")   # 整行形如【xxx】才认；xxx 作为小标题文字

# 图注识别（图片的下一段）：
#   带编号：图1-1：xxx / 图 1-1 xxx / 图2-6：xxx …… → 整行作为图注（保留编号）
#   旧写法：图：xxx → 去掉「图：」前缀，取后面的说明
#   另外，Word「题注」样式(Caption)的段落也直接当图注
CAP_NUM_RE = re.compile(r"^图\s*\d+(?:\s*[-－—–.]\s*\d+)*(?:\s*[:：、.．)）]\s*|\s+|(?=[^\d\s])).+$")
CAP_PLAIN_RE = re.compile(r"^(?:图片说明|图注说明|图片名|图片|图注|图说|照片说明|说明|图)\s*[:：]\s*(.+)$")
CAP_STYLE_RE = re.compile(r"题注|caption", re.I)


def caption_text(para):
    # Text in Word textboxes may be absent from Paragraph.text.
    text = para.text.strip()
    if not text:
        text = "".join(node.text or "" for node in para._p.iter(qn("w:t"))).strip()
    return text.replace("\u2060", "").replace("\ufeff", "")


def paragraph_style_name(para):
    """Some documents lack a default style or reference an undefined style."""
    return getattr(para.style, "name", "") or ""


def paragraph_is_quote(para):
    """Identify quote paragraph styles, including localized/custom descendants.

    Do not infer semantic quotes from indentation, quotation marks or arbitrary
    style names containing '引用': bibliography and note styles are different.
    """
    normalize = lambda value: re.sub(r'[\s_-]+', '', value or '').casefold()
    quote_styles = {'quote', 'intensequote', 'blockquote', '引用', '明显引用', '引用段落'}
    nonquote_styles = {'bibliography', 'citation', 'footnotetext', 'endnotetext',
                       'footnotereference', 'endnotereference', '参考文献', '引文目录',
                       '脚注', '脚注文本', '脚注文字', '尾注', '尾注文本', '尾注文字'}
    style, seen, names = para.style, set(), set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        names.update((normalize(style.name), normalize(style.style_id)))
        style = style.base_style
    return not names.intersection(nonquote_styles) and bool(names.intersection(quote_styles))


def quote_markdown(para):
    """Prefix every physical line so manual breaks stay inside the quote."""
    return '\n'.join('> ' + line if line else '>'
                     for line in paragraph_markdown(para).split('\n'))


def find_caption(paras, index):
    """Skip empty paragraphs, never cross an intervening table, heading or image."""
    previous = paras[index]
    for j in range(index+1, len(paras)):
        candidate = paras[j]
        if isinstance(candidate, Table):
            return None, index
        if previous._p.getnext() is not candidate._p:
            return None, index
        if candidate._p.find(".//"+qn("a:blip")) is not None:
            return None, index
        if paragraph_heading_level(candidate):
            return None, index
        text = caption_text(candidate)
        if text:
            return match_caption(candidate), j
        previous = candidate
    return None, index


def match_caption(para):
    """这一段是不是图注？是则返回图注文字，否则返回 None。"""
    t = caption_text(para)
    if not t:
        return None
    if CAP_STYLE_RE.search(paragraph_style_name(para)):
        return t
    if CAP_NUM_RE.match(t):          # 图1-1：xxx —— 整行都要（编号是图注的一部分）
        return t
    m = CAP_PLAIN_RE.match(t)        # 图：xxx —— 只取说明部分（保持旧行为）
    if m:
        return m.group(1).strip()
    return None


def heading_level(style_name):
    """按样式名返回标题层级 1~6，非标题（正文）返回 0。"""
    m = re.search(r"(?:heading|标题)\s*([1-6])", style_name, re.I)
    return int(m.group(1)) if m else 0


def paragraph_heading_level(para):
    """Recognize whole-paragraph heading character styles, ignoring whitespace runs."""
    level = heading_level(paragraph_style_name(para))
    if level:
        return level
    levels = []
    for run in paragraph_runs(para):
        if not run.text.strip():
            continue
        style, seen, run_level = run.style, set(), 0
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            run_level = heading_level(style.name or '')
            if run_level:
                break
            style = style.base_style
        levels.append(run_level)
    return levels[0] if levels and levels[0] and all(value == levels[0] for value in levels) else 0


def clean_title(s):
    """去掉学员加的「标题1:」「标题：」这类占位前缀。"""
    return re.sub(r"^标题[0-9\s]*[:：]\s*", "", s).strip()


def _empty(paras, j):
    return j < 0 or j >= len(paras) or not paras[j].text.strip()


def paragraph_runs(para):
    """Include hyperlink text in document order, as well as ordinary runs."""
    return [Run(node, para) for node in para._p.xpath("./w:r | ./w:hyperlink/w:r")]


def effective_bold(run, para, property_name="bold"):
    """Resolve direct formatting and Word's toggle properties in style chains."""
    direct = getattr(run, property_name)
    if direct is not None:
        return direct  # Explicit False must override inherited formatting too.
    defaults = para.part.document.styles.element.xpath(
        "./w:docDefaults/w:rPrDefault/w:rPr/w:" + ("b" if property_name == "bold" else "i")
    )
    bold = bool(defaults and defaults[0].val)
    for style in (para.style, run.style):
        chain, seen = [], set()
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            chain.append(style)
            style = style.base_style
        for ancestor in reversed(chain):
            if getattr(ancestor.font, property_name):
                bold = not bold
    return bold


def paragraph_markdown(para):
    """Merge adjacent equally formatted runs before adding Markdown markers."""
    groups = []
    for run in paragraph_runs(para):
        if not run.text:
            continue
        formatting = (effective_bold(run, para), effective_bold(run, para, "italic"))
        if groups and groups[-1][0] == formatting:
            groups[-1][1] += run.text
        else:
            groups.append([formatting, run.text])
    parts = []
    for (bold, italic), text in groups:
        marker = ('**' if bold else '') + ('*' if italic else '')
        if marker:
            text = "\n".join(
                re.sub(r"^(\s*)(\S(?:.*\S)?)(\s*)$",
                       lambda m: m[1] + marker + m[2] + marker + m[3], line)
                for line in text.split("\n")
            )
        parts.append(text)
    # A single manual break stays inside a paragraph. Repeated manual breaks
    # visually separate paragraphs in pasted manuscripts, so preserve that intent.
    text = "".join(parts).strip()
    tokens = re.split(r'(\n(?:[ \t]*\n)*)', text)
    return ''.join('\n\n' if token.count('\n') >= 2 else '\\\n' if token.startswith('\n') else token
                   for token in tokens)


def extracted_image(blip, blob, ext):
    """Bake EXIF orientation and this picture's Word rotation into PNG pixels."""
    picture = blip
    while picture is not None and picture.tag != qn('pic:pic'):
        picture = picture.getparent()
    transform = picture.find('./' + qn('pic:spPr') + '/' + qn('a:xfrm')) if picture is not None else None
    rotation = float(transform.get('rot', '0')) / 60000 if transform is not None else 0
    flip_h = transform is not None and transform.get('flipH', '').lower() in ('1', 'true', 'on')
    flip_v = transform is not None and transform.get('flipV', '').lower() in ('1', 'true', 'on')
    from PIL import Image, ImageOps
    # Leave unmodified images byte-for-byte intact, including vector formats.
    try:
        with Image.open(io.BytesIO(blob)) as source:
            orientation = source.getexif().get(274, 1)
            if not (rotation % 360 or flip_h or flip_v or orientation not in (1, None)):
                return blob, ext
            image = ImageOps.exif_transpose(source).convert('RGBA')
            if flip_h:
                image = ImageOps.mirror(image)
            if flip_v:
                image = ImageOps.flip(image)
            if rotation % 360:
                # DrawingML uses clockwise angles; Pillow uses counterclockwise.
                image = image.rotate(-rotation, expand=True)
            output = io.BytesIO()
            image.save(output, format='PNG')
            return output.getvalue(), 'png'
    except Exception as error:
        if rotation % 360 or flip_h or flip_v:
            raise RuntimeError('无法保留 Word 图片的旋转方向，请将该图片另存为 PNG 后重新插入。' + str(error)) from None
        return blob, ext


def table_markdown(table):
    rows=[]
    for row in table.rows:
        cells=[]
        seen=set()
        for cell in row.cells:
            # Markdown has no merged cells: retain text in its first grid slot.
            text='' if cell._tc in seen else '<br>'.join(paragraph_markdown(p) for p in cell.paragraphs)
            seen.add(cell._tc)
            cells.append(text.replace('&','&amp;').replace('|','&#124;').replace('\\\n','<br>').replace('\n','<br>'))
        rows.append(cells)
    if not rows:return ''
    width=max(map(len,rows))
    rows=[row+['']*(width-len(row)) for row in rows]
    line=lambda row:'| '+' | '.join(row)+' |'
    return '\n'.join([line(rows[0]),line(['---']*width)]+[line(row) for row in rows[1:]])


def convert(src, out=None, bracket_subtitle=None):
    if bracket_subtitle is None:
        bracket_subtitle = BRACKET_AS_SUBTITLE
    src = os.path.abspath(src)
    doc = Document(src)
    if out is None:
        out = os.path.splitext(src)[0] + ".md"
    img_dir = os.path.join(os.path.dirname(src), "图")
    os.makedirs(img_dir, exist_ok=True)

    paras = [Paragraph(node,doc) if node.tag==qn('w:p') else Table(node,doc)
             for node in doc.element.body if node.tag in (qn('w:p'),qn('w:tbl'))]
    n = len(paras)
    lines, suspicious = [], []
    img_no = 0
    table_no = 0
    table_notes = []
    list_counters = {}
    i = 0
    while i < n:
        p = paras[i]
        if isinstance(p,Table):
            table_no+=1
            if p._tbl.find('.//'+qn('w:gridSpan')) is not None or p._tbl.find('.//'+qn('w:vMerge')) is not None:
                table_notes.append(f'表格 {table_no}：合并单元格已转为普通网格，请检查结构。')
            if p._tbl.find('.//'+qn('a:blip')) is not None or any(node is not p._tbl for node in p._tbl.iter(qn('w:tbl'))):
                table_notes.append(f'表格 {table_no}：包含表内图片或嵌套表格，当前只保留单元格段落文字，请人工核对。')
            lines.append(table_markdown(p));i+=1;continue
        text = p.text.strip()
        style = paragraph_style_name(p)

        # 图片段落：提取到 图/imgN.png，生成 ![](图/imgN.png)；下一段是图注（图：xxx / 图1-1：xxx / 题注样式）
        blip = p._p.find(".//" + qn("a:blip"))
        if blip is not None:
            rid = blip.get(qn("r:embed"))
            part = doc.part.related_parts.get(rid)
            if part is not None:
                ext = part.content_type.split("/")[-1].lower()
                ext = IMG_EXT.get(ext, ext)
                blob, ext = extracted_image(blip, part.blob, ext)
                img_no += 1
                fn = f"img{img_no}.{ext}"
                with open(os.path.join(img_dir, fn), "wb") as f:
                    f.write(blob)
                # Prefer explicit same-paragraph caption; otherwise scan past blanks.
                inline_caption = match_caption(p) if text else None
                caption = inline_caption
                if caption is None:
                    caption, caption_index = find_caption(paras, i)
                    if caption is not None:
                        i = caption_index
                if text and inline_caption is None:
                    # Do not silently discard text that shares an image paragraph.
                    lines.append(paragraph_markdown(p))
                lines.append(f"![{caption or ''}](图/{fn})")
            i += 1
            continue

        if not text:
            i += 1
            continue

        # Explicit standalone appendix labels remain structural even when
        # the original document omitted a Word heading style.
        appendix_title=re.fullmatch(r'附[\s　]*[录錄](?:[一二三四五六七八九十百零〇两0-9A-Za-z]+)?(?:[\s:：、].*)?',text)
        if appendix_title and len(text)<=80 and not paragraph_is_quote(p):
            lines.append('# '+re.sub(r'^附[\s　]*[录錄]','附录',text))
            i+=1;continue

        # 有标题样式的：直接映射
        level = paragraph_heading_level(p)
        if level:
            t = clean_title(text)
            if bracket_subtitle:            # 开关打开：标题若整段被【】包起来，去掉【】（如「标题5」样式的小节）
                bm = BRACKET_SUB_RE.match(t)
                if bm:
                    t = bm.group(1).strip()
            if level <= 4 and t.startswith('附录'):
                lines.append(f"# {t}")
            elif level == 4 and (any(t.startswith(key) for key in PREFACE_KEYS) or re.match(r'^(?:后记|跋)(?:[\s:：、—–-]|$)',t)):
                if t.startswith("前沿"):
                    t = "前言" + t[len("前沿"):]
                lines.append(f"# {t}")
            else:
                lines.append(f"{'#' * level} {t}")
            i += 1
            continue

        # Quote semantics precede list/bracket heuristics: quoted numbered text
        # or 【words】 must not become top-level lists or headings.
        if paragraph_is_quote(p):
            lines.append(quote_markdown(p))
            i += 1
            continue

        # 开关打开时：整段被【】包起来 → 正文小标题（#####），去掉【】
        if bracket_subtitle:
            bm = BRACKET_SUB_RE.match(text)
            if bm:
                lines.append(f"##### {bm.group(1).strip()}")
                i += 1
                continue

        # 加粗是正文强调，不据此推断文章边界；文章标题由 Word 标题样式决定。
        from manuscript_lists import list_item, word_list_marker
        marker=word_list_marker(p,list_counters)
        manual=list_item(text)
        if marker:
            lines.append(marker+paragraph_markdown(p));i+=1;continue
        if manual:
            kind,value=manual
            prefix='- ' if kind=='li' or value['type']=='bullet' else str(value['number'])+'. '
            formatted=paragraph_markdown(p)
            formatted=re.sub(r'^(\*{1,3})?\s*(?:\d{1,4}[.．、)]\s*|[-+*]\s+|[·•●▪‣]\s*)',lambda m:m[1] or '',formatted)
            lines.append(prefix+formatted);i+=1;continue

        lines.append(paragraph_markdown(p))
        i += 1

    with open(out, "w", encoding="utf-8") as f:
        f.write("\n\n".join(lines) + "\n")

    print(f"已生成 {out}")
    print(f"提取图片 {img_no} 张 → {img_dir}")
    print(f'保留表格 {table_no} 张')
    for note in table_notes:print(note)
    if suspicious:
        print(f"\n以下 {len(suspicious)} 处是「样式丢失后靠猜」的标题，请人工核对：")
        for kind, t in suspicious:
            print(f"  [{kind}] {t}")
    return out, img_no


if __name__ == "__main__":
    args = sys.argv[1:]
    bracket = False
    if "--bracket-subtitle" in args:
        bracket = True
        args.remove("--bracket-subtitle")
    if not args:
        print("用法：python word2md.py \"学员.docx\" [输出.md] [--bracket-subtitle]")
        print("  --bracket-subtitle  把整段被【】包起来的行当正文小标题（#####，去掉【】）；默认关闭")
        sys.exit(1)
    convert(args[0], args[1] if len(args) > 1 else None, bracket_subtitle=bracket or None)
