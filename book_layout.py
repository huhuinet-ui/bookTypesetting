# -*- coding: utf-8 -*-
"""把 .md 纯文本自动排成一本 Word 书稿（参考书风格）。

用法（在命令行里运行）：
    python book_layout.py "要排版的书.md" ["书名"]
    例如：python book_layout.py "深度写作营.md" "我与我·深度写作营文集"

运行后，会在源文件同一目录下生成一个名字带"_排版"的 Word 文件。
想改样式：只改下面"样式参数区"里的数值，改完重新运行本脚本即可。

--------------------- 源文件的约定写法 ---------------------
  # 自序 / # 前言 / # 序言 / # 代序 / # 写在前面
                         （可选）前言页；排在目录之前，下面是前言正文（可多段）
  # 后记 / # 跋          （可选）后记页；排在正文之后，下面是后记正文（可多段）

  ### 第一章            （可选）章节名，章节页会单独占一页
  简介：……             （可选）紧跟章节名写一行，作为章节页文本框里的引言

  #### 标题：文章标题    （必填）一篇文章的开头
  作者：xxx             （可选）作者；没有作者就不画标题下划线和作者名
  诗歌：                （可选）整篇按诗歌排版：每个 ##### 是一首诗（一首一页、诗句居中）
  （正文段落，空行分段）

  {{文字}}              （可选）特殊字体标记，字体=F_BODY_ALT。三种写法：
                        · 段内几个字：正文里{{这几个字}}换字体
                        · 一整段　　：{{整段用大括号包起来}}
                        · 连续多段　：单独一行 {{ 开始、单独一行 }} 结束，中间各段整体换字体
                        可与 **着色** 叠加。分隔符在 ALT_OPEN / ALT_CLOSE 改，字体在 F_BODY_ALT 改。

  ##### 小标题：xxx      （可选）文章内的小节标题，加粗左对齐

  图片：C:\\图\\a.jpg   （可选）插图，插在正文当前位置（自定义写法）
  图片名：这是图片名称  （可选）图注，紧跟图片下方、居中
  也支持标准 Markdown 写法：![图注](图/a.jpg)   （Pandoc 等工具从 Word 转出的图）
  图片路径写相对路径时，会按「本 .md 文件所在目录」去找（换电脑不用改路径）
-----------------------------------------------------------
"""
import io, os, re, sys, math, html
import contextlib
import tempfile
if (getattr(sys.stdout, "encoding", "") or "").lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

from docx import Document
from docx.shared import Pt, Mm, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement, parse_xml

# ============================================================
#  样式参数区 —— 想改排版，只改这里（改完重新运行本脚本）
#  单位：mm=毫米  cm=厘米  pt=磅(1磅≈0.35毫米)
#  常用字号对照：小五=9磅、五号=10.5磅、小四=12磅、四号=14磅、三号=16磅、小二=18磅
# ============================================================

# ---- 输入与输出 ----
SRC = sys.argv[1] if len(sys.argv) > 1 else r"D:\纸质文集\我与我·深度写作营文集(第一期).md"
# SRC：要排版的源文件（.md 纯文本）。一般不用改，运行命令时把文件名传进来即可。
BOOK_NAME = sys.argv[2] if len(sys.argv) > 2 else "我与我·深度写作营文集"
# BOOK_NAME：显示在每一页页眉上的书名。
LIMIT = None
# LIMIT：只排前几篇。None=排全部；填 2 就只排前 2 篇（改样式想快速看效果时用）。
NAME = os.path.splitext(os.path.basename(SRC))[0] + "_排版"
# NAME：生成的 Word 文件名（默认 = 源文件名 + "_排版"），一般不用改。
OUT_DIR = os.path.dirname(os.path.abspath(SRC))
# OUT_DIR：生成的 Word 文件保存到哪个文件夹（默认和源文件放一起），一般不用改。

# ---- 纸张与页边距 ----
PAGE_W, PAGE_H = 140, 200
# 纸张大小（毫米）：宽 140 × 高 200。这是裁切后的「成品尺寸」。
BLEED_MM = 3
PRINT_MARGIN_MM = 10

def page_inset():
    return BLEED_MM + PRINT_MARGIN_MM

# 出血量（毫米）：0=不加出血（屏幕看/普通打印）；送印厂付印时改成 3。
# 页面包含成品、四边出血及标记留白，默认 140×200 + 2×(3+10) = 166×226 mm。
M_TOP, M_BOT = 32, 20
# 相对成品裁切线的页边距：上 32、下 20 mm。
M_LEFT, M_RIGHT = 27, 19
# 相对成品裁切线的页边距：内侧 27、外侧 19 mm，左右页镜像。
HEADER_DIST = 11
# 页眉位置：页眉文字距离页面顶部 24 毫米（参考《秀茹的一生》实测）。

# ---- 字体（需要电脑里装了这些字体才生效，否则 Word 会用宋体替代显示）----
F_TITLE = "方正清刻本悦宋简体"    # 文章标题 / 章节名 / 前言后记标题用什么字体
F_AUTHOR = "方正楷体简体"        # 作者名字用什么字体
F_BODY = "方正书宋_GBK"          # 正文用什么字体
F_BODY_ALT = "方正楷体_GBK"      # 正文里「特殊字体段/字」用什么字体：源文件里用 {{ }} 包起来的部分即用它（详见下方 ALT_OPEN 说明）
F_HEAD = "方正清刻本悦宋简体"    # 页眉上的书名用什么字体
F_NUM = "方正楷体简体"           # 页码用什么字体

# ---- 章节页字体 ----
F_CHAPTER_NUMBER = "方正清刻本悦宋简体"
F_CHAPTER_TITLE = "方正清刻本悦宋简体"
F_CHAPTER_INTRO = "方正书宋_GBK"

# ---- 文章标题 ----
TITLE_SIZE = 15
# 标题字号（磅）：14 磅《秀茹的一生》，就是 Word 里的"四号"。
TITLE_TOP_LINES = 3
# 标题上方空几行：每篇开头，标题从页面顶部往下空 3 行才开始（参考《秀茹的一生》：标题距上边距约 20mm）。
RULE_W, RULE_COLOR, RULE_PT = 2.54, "000000", 0.5
# 标题下面的那条横线：宽 2.54 厘米、黑色(#000000)、粗细 0.5 磅。
TITLE_BODY_GAP_LINES = 3
# 标题（含横线、作者名）到正文之间空几行：0=紧挨着，几就是空几行。
DECO_W, DECO_H = 34.02, 72.57
DECO_ON = True  # 是否展示文章标题旁的矩形装饰
BODY_EACH_LINE = False  # 旧 MD 可选择将每个物理行视为独立段落
LIST_AFTER = 4
LIST_INDENT = 2
APPENDIX_LABEL_ON = True
APPENDIX_LABEL_SIZE = 18
TITLE_FIT_PLAN = {}
YEAR_SIZE = 13
F_YEAR = '方正楷体_GBK'
YEAR_RULE_W, YEAR_RULE_PT = 2.56, .25
YEAR_RULE_BEFORE, YEAR_RULE_AFTER = 9.75, 17.3
YEAR_BODY_GAP = 78


def fitted_title_size(kind, text, base):
    """Reuse browser font measurements so preview and native Word share sizes."""
    size = TITLE_FIT_PLAN.get((kind, text), base)
    if not isinstance(size, (float, int)) or isinstance(size, bool) or not 0 < size <= base:
        return base
    return size
# 外侧装饰矩形约 12 × 25.6 mm，填充色为书籍主色调。
DECO_X = -8.5
# 距成品外边缘 -3 mm：伸入出血区。右页在右、左页在左。
DECO_TOP = 140.31
# 距成品顶端 49.5 mm，由参考 PDF 的 62.5 mm 减去 13 mm 裁切偏移。

# ---- 书籍主色调（统一控制：作者名、章节页底色、标题装饰矩形）----
# 已用色清单（给不同学员配色时避开这些、别撞色；换色后请在此追加一行）：
#   #DEB887 = RGBColor(0xDE, 0xB8, 0x87)  棕褐色    —— 小维《你总是有选择地》
#   #A1DBED = RGBColor(0xA1, 0xDB, 0xED)  淡天蓝    —— 江江《行囊里的星光——给钰宝的三十个人生锦囊》
BOOK_COLOR = RGBColor(0xA1, 0xDB, 0xED)
# 书籍主色调：当前=淡天蓝 #A1DBED（江江《行囊里的星光》）。同时用于①作者名颜色 ②章节页整页底色 ③每篇标题处的装饰矩形。
# 换主色只改这一行即可（改成黑色就写 RGBColor(0, 0, 0)）。

# ---- 作者名 ----
AUTHOR_SIZE = 13
# 作者名字号（磅）：13 磅。

# ---- 正文 ----
BODY_SIZE = 10.5
# 正文字号（磅）：9 磅，就是 Word 里的"小五"。
BODY_INDENT = 2
# 首行缩进：每个自然段的第一行往里缩进 2 个汉字。
BODY_AFTER = 17.5
# 段后间距（磅）：每段结束后空 19.5 磅，让段与段之间有空隙。
BODY_LINE = 17.5
# 行距（磅）：行与行之间固定 19.5 磅，约等于字号的 2 倍，行距较宽松。

# ---- 正文标记着色（源文件里用 **文字** 包起来的部分）----
MARK_MODE = "color"            # bold=保留加粗；color=取消加粗并改为目标颜色
MARK_COLOR_ON = True
# 开关：**文字** 标记的部分要不要上色（只上色、不加粗）。True=上色；False=不上色、保持黑色。
MARK_COLOR = None
# 标记文字的颜色。None=自动用书籍主色调 BOOK_COLOR；想自定义就写 RGBColor(红, 绿, 蓝)，例如黑色 RGBColor(0, 0, 0)。

# ---- 特殊字体标记（源文件里用 {{文字}} 包起来的部分，改用 F_BODY_ALT 字体，字体名在上方 F_BODY_ALT 改）----
ALT_OPEN, ALT_CLOSE = "{{", "}}"
# 三种写法，覆盖「几个字 / 一整段 / 连续多段」：
#   段内几个字：普通文字{{这几个字用特殊字体}}普通文字
#   一整段　　：{{把整段用大括号包起来}}
#   连续多段　：单独一行写 {{  开始，单独一行写 }}  结束，中间所有段落整体用特殊字体
# 可与 **着色** 叠加使用。想换分隔符就改 ALT_OPEN / ALT_CLOSE。
_MARK_TOKEN_RE = re.compile("(" + "|".join(re.escape(t) for t in ("\\*", "**", "*", ALT_OPEN, ALT_CLOSE)) + ")")

# ---- 分页控制（解决「一页只剩一两行字」的孤行）----
WIDOW_CONTROL = True
# 孤行控制：段落跨页时，Word 每页至少保留 2 行，消除「下一页只剩 1 行」的孤行。
# 这是 Word 排版里最常用、零副作用的做法，建议一直开着。
KEEP_TOGETHER = False
# 段中不分页：整个段落不在页中间断开，放不下就整段挪到下一页。
# 能彻底消除「一页只剩 1~2 行」，但段落偏长时页面底部会留白。想更彻底就改成 True。

# ---- 小标题（文章内的小节标题，如「目标感治好了我的矫情」）----
TITLE_PAGE_COLOR = None      # None 跟随书籍主色调，也可设为 RGBColor
SUBTITLE2_SIZE = 9
SUBTITLE2_COLOR = RGBColor(0, 0, 0)
SUBTITLE2_BEFORE = 6
SUBTITLE2_AFTER = 3
SUBTITLE_BOLD = True
SUBTITLE_COLOR = RGBColor(0, 0, 0)
SUBTITLE_BG_ON = False
SUBTITLE_BG_COLOR = "FFF2CC"
# 小标题是否加粗。True=加粗左对齐（和正文同字号 9 磅）。

# ---- 章节页（篇章页）----
VOLUME_NUMBER_SIZE = 22       # 分篇页序号字号（磅）
VOLUME_TITLE_SIZE = 22        # 分篇页名称字号（磅）
VOLUME_INTRO_SIZE = 12        # 分篇页引言字号（磅）
CHAPTER_SIZE = 18
# 章节名字号（磅）：14 磅，和文章标题一样大。
CHAPTER_TOP_LINES = 8
# 章节名从页顶往下空几行（用空段落占位，1 行≈正文字行高）。
CHAPTER_RULE_W = 4.36
# 章节名下面的居中下划线宽度（厘米）。
CHAPTER_RULE_PT = 1.0
# 章节名下面的下划线粗细（磅）。

# ---- 章节页文本框（章节名下方，可写一小段引言）----
INTRO_SIZE = 12
# 文本框内文字字号（磅）：12 磅。
INTRO_BOX_W = 8.34
# 文本框宽度（厘米），页面里居中摆放；框内文字左对齐。

# ---- 前言 / 后记页 ----
FRONT_SIZE = 14
# 前言/后记大标题字号（磅）：20 磅加粗居中，和目录大标题一样。
FRONT_TOP_LINES = 1
# 前言/后记标题从页顶往下空几行。

# ---- 插图 ----
CAPTION_SIZE = 8
# 图注字号（磅）：9 磅，居中加粗，放在图片正下方。
IMAGE_MAX_W = None
# 插图最大宽度（厘米）。None=自动用版心宽（=纸张宽-左右边距），超过会自动缩到该宽度。
IMG_ONLY_PAGE_LIFT_LINES = 2 # 连续图片页顶部增加的正文行数；0关闭
IMG_SIDE_EXTEND = 0          # 左右各允许超出版心的毫米数
IMG_AFTER = 6                 # 图片组独立段后距（磅）
IMG_ALLOW_UPSCALE = False     # 是否允许小图放大
IMG_MAX_W_RATIO = 0.9
# 图片最大宽度占版心宽的比例（0~1）。改小图片会等比变小，一页能多放几张；1.0=占满版心宽。

# ---- 插图装饰（图片底下衬色块 + 图注引线，参考《秀茹的一生》）----
IMG_BLOCK_ON = True
# 开关：图片底下要不要衬一块色块（像照片贴在卡纸上）。True=有；False=没有。
IMG_BLOCK_COLOR = None
# 色块颜色。None=自动用书籍主色调 BOOK_COLOR；想自定义就写 RGBColor(红,绿,蓝)。
IMG_BLOCK_SIZE = 0.7
# 色块的尺寸 = 图片长宽的该比例。0.5=色块长宽各为图片的一半。
IMG_BLOCK_EXPOSE = 6
# 色块往左下角露出的量（磅）：左、下各露出这么多，其余部分被图片盖住。
IMG_LINE_ON = True
# 开关：图注要不要用折线连到图片（引线）。True=有；False=没有。
IMG_LINE_COLOR = None
# 引线颜色。None=黑色；想自定义就写 RGBColor(红,绿,蓝)。
IMG_LEADER_LENGTH = 15        # 图片底部至 L 形拐角的竖线长度（磅）
IMG_LINE_GAP = 6
# 图片和图注之间的空隙（磅）：引线竖线就画在这段空隙里，图注会跟着往下移。

# ---- 诗歌排版（源文件里用「诗歌：」标记整篇为诗歌）----
POEM_TITLE_SIZE = 12
POEM_STYLE = '版式一：居中诗句'
# 诗题字号（磅）。
POEM_TOP_LINES = 4
# 每首诗（从第二首起）从页顶往下空几行。
POEM_TITLE_AFTER = 12
# 诗题到副题/诗句的空隙（磅）。
POEM_META_SIZE = 9
# 副题（——xxx）/日期（xxxx年xx月）字号（磅）。
POEM_META_AFTER = 10
# 副题/日期到诗句的空隙（磅）。
POEM_LINE_SIZE = 10.5
# 诗句字号（磅）。
POEM_LINE = 26
# 诗句行距（磅，固定）。
POEM_STANZA_GAP = 14
# 诗节（空行）之间的额外空隙（磅）。

# ---- 页眉与页码 ----
HEAD_SIZE = 6
# 页眉第一行字号（磅）：6 磅小字（奇数页=章节名、偶数页=书名）。
NUM_SIZE = 7
# 页码字号（磅）：7 磅，带下划线。
# 页眉规则：奇数页「章节名+页码」靠右（右对齐）；偶数页「书名+页码」靠左（左对齐）。
# 原因：书翻开时，奇数页（右页）的外侧在右、偶数页（左页）的外侧在左，页眉统一放外侧。
# 页码按全书页数补零（87 页→01、123 页→001），位数由 book_full.py 自动算。

# ---- 四角裁切标记（角线）----
CROP_MARKS = True
# 是否在每页四角加裁切角线（印刷裁切定位用）。True=加；屏幕预览想干净就设 False。
CROP_BLACK_W = 0.1
# 角线黑线粗细（毫米）。
CROP_WHITE_W = 0.5
# 角线白线（挖空）粗细（毫米）。白线比黑线粗、垫在黑线下面，让黑线在有色底色上也看得清。
# ============================================================

LEFT = WD_ALIGN_PARAGRAPH.LEFT
RIGHT = WD_ALIGN_PARAGRAPH.RIGHT
CENTER = WD_ALIGN_PARAGRAPH.CENTER
JUSTIFY = WD_ALIGN_PARAGRAPH.JUSTIFY
BLACK = RGBColor(0, 0, 0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def add_anchor(p, token):
    """Add a nonprinting bookmark without changing title width or pagination."""
    if token:
        start = OxmlElement('w:bookmarkStart')
        ident = str(len(p.part.element.findall('.//' + qn('w:bookmarkStart'))))
        start.set(qn('w:id'), ident)
        start.set(qn('w:name'), token)
        end = OxmlElement('w:bookmarkEnd')
        end.set(qn('w:id'), ident)
        p._p.insert(1 if p._p.pPr is not None else 0, start)
        p._p.append(end)


def R(p, text, cn=None, size=None, color=BLACK, bold=False,
      underline=False, af="Times New Roman", italic=False):
    if cn is None: cn = F_BODY
    if size is None: size = BODY_SIZE
    r = p.add_run(text)
    r.font.name = af
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.underline = underline
    r.font.color.rgb = color
    r._element.rPr.rFonts.set(qn("w:eastAsia"), cn)
    return r


def add_bullet_para(p, text):
    # Word's native list style retains editable bullets and hanging indentation.
    p.style = 'List Bullet'
    set_para(p, LEFT, 0, LIST_AFTER, BODY_LINE)
    p.paragraph_format.keep_together = True
    p.paragraph_format.widow_control = True
    p.paragraph_format.keep_with_next = False
    p.paragraph_format.left_indent = Pt(BODY_SIZE * LIST_INDENT)
    p.paragraph_format.first_line_indent = Pt(-BODY_SIZE * LIST_INDENT)
    add_body_para(p, text)


def add_list_para(p, item):
    from docx.enum.text import WD_TAB_ALIGNMENT
    marker=str(item['number'])+'.' if item['type']=='number' else '•'
    hanging=max(LIST_INDENT,len(marker)*.6+1)*BODY_SIZE
    level=item.get('level',0)*LIST_INDENT*BODY_SIZE
    set_para(p,LEFT,0,LIST_AFTER,BODY_LINE)
    p.paragraph_format.keep_together = True
    p.paragraph_format.widow_control = True
    p.paragraph_format.keep_with_next = False
    p.paragraph_format.left_indent=Pt(level+hanging)
    p.paragraph_format.first_line_indent=Pt(-hanging)
    p.paragraph_format.tab_stops.add_tab_stop(Pt(level+hanging),WD_TAB_ALIGNMENT.LEFT)
    R(p,marker+'\t',size=BODY_SIZE)
    add_body_para(p,item['text'])


def add_secondary_subtitle(p, text):
    set_para(p, LEFT, SUBTITLE2_BEFORE, SUBTITLE2_AFTER, max(BODY_LINE, SUBTITLE2_SIZE*1.4))
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.keep_together = True
    R(p, text, cn=F_BODY, size=SUBTITLE2_SIZE, bold=True, color=SUBTITLE2_COLOR)


def add_subtitle(p, text):
    run = R(p, text, cn=F_BODY, size=BODY_SIZE, bold=SUBTITLE_BOLD,
            color=SUBTITLE_COLOR)
    if SUBTITLE_BG_ON:
        shading = OxmlElement('w:shd')
        shading.set(qn('w:val'), 'clear')
        shading.set(qn('w:fill'), SUBTITLE_BG_COLOR)
        run._r.get_or_add_rPr().append(shading)
    return run


def add_quote_para(paragraph, text):
    """Editable quoted prose, matching the preview's indent and neutral rule."""
    from docx.enum.style import WD_STYLE_TYPE
    styles = paragraph.part.document.styles
    if 'Quote' not in styles:
        styles.add_style('Quote', WD_STYLE_TYPE.PARAGRAPH)
    paragraph.style = styles['Quote']
    set_para(paragraph, LEFT, 0, BODY_AFTER, BODY_LINE)
    paragraph.paragraph_format.left_indent = Pt(BODY_SIZE*2)
    paragraph.paragraph_format.right_indent = Pt(0)
    paragraph.paragraph_format.first_line_indent = Pt(0)
    properties = paragraph._p.get_or_add_pPr()
    indent = properties.find(qn('w:ind'))
    indent.set(qn('w:firstLineChars'), '0')
    borders = OxmlElement('w:pBdr')
    rule = OxmlElement('w:left')
    for key, value in {'val':'single','sz':'12','space':'4','color':'E7E6E6'}.items():
        rule.set(qn('w:'+key), value)
    borders.append(rule)
    properties.append(borders)
    add_body_para(paragraph, text, cn=F_BODY, size=BODY_SIZE)


def add_body_para(p, text, cn=None, alt_cn=None, size=None, alt_open=False):
    """渲染正文段落，支持两种行内标记（可叠加）：
       **文字**  → 着色（颜色见 MARK_COLOR_ON / MARK_COLOR，只上色不加粗）
       {{文字}}  → 改用特殊字体 alt_cn（默认取 F_BODY_ALT）
    alt_open=True 表示进入本段时特殊字体已开启（供连续多段的块标记续接）。
    返回段末的特殊字体开关状态，供下一段继承。"""
    # Prevent Word from expanding character spacing before Shift+Enter.
    settings = p.part.document.settings.element
    compat = settings.find(qn('w:compat'))
    if compat is None:
        compat = OxmlElement('w:compat'); settings.append(compat)
    flag = compat.find(qn('w:doNotExpandShiftReturn'))
    if flag is None:
        flag = OxmlElement('w:doNotExpandShiftReturn'); compat.append(flag)
    flag.set(qn('w:val'), '1')
    if cn is None: cn = F_BODY
    if size is None: size = BODY_SIZE
    if alt_cn is None:
        alt_cn = F_BODY_ALT
    mark_color = (MARK_COLOR if MARK_COLOR is not None else BOOK_COLOR) if MARK_COLOR_ON else BLACK
    colored, italic, alt, buf = False, False, alt_open, []
    tokens = _MARK_TOKEN_RE.split(text)
    paired, pending, offset = set(), None, 0
    for index, token in enumerate(tokens):
        start = offset
        offset += len(token)
        if token != "*":
            continue
        before = text[start-1] if start else ""
        after = text[start+1] if start+1 < len(text) else ""
        if pending is not None and before and not before.isspace():
            paired.update((pending, index))
            pending = None
        elif after and not after.isspace():
            pending = index

    def flush():
        if buf:
            R(p, "".join(buf), cn=(alt_cn if alt else cn), size=size,
              color=(mark_color if colored and MARK_MODE == "color" else BLACK),
              bold=(colored and MARK_MODE == "bold"), italic=italic)
            buf.clear()

    for index, tok in enumerate(tokens):
        if tok == "**":
            flush(); colored = not colored
        elif tok == "*" and index in paired:
            flush(); italic = not italic
        elif tok == "\\*":
            buf.append("*")
        elif tok == ALT_OPEN:
            flush(); alt = True
        elif tok == ALT_CLOSE:
            flush(); alt = False
        elif tok:
            buf.append(tok)
    flush()
    return alt


def add_page_field(p, size, cn, color=BLACK, underline=False, pad=None):
    # pad：页码补零到几位（pad=3 → 001、002……）；None=不补零
    instr = ' PAGE \\# "%s" ' % ("0" * pad) if pad else " PAGE "
    r1 = p.add_run(); f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin"); r1._r.append(f1)
    r2 = p.add_run(); it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr; r2._r.append(it)
    r3 = p.add_run(); f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate"); r3._r.append(f2)
    r4 = p.add_run(str(1).zfill(pad) if pad else "1")
    r5 = p.add_run(); f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end"); r5._r.append(f3)
    for r in (r1, r2, r3, r4, r5):
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.font.color.rgb = color
        r.font.underline = underline
        rPr = r._element.get_or_add_rPr()
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts"); rPr.append(rf)
        rf.set(qn("w:eastAsia"), cn)
    return r4


def set_para(p, align=LEFT, before=0, after=0, line=None, indent_chars=None):
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = Pt(line) if line != 1.0 else 1.0
    pf.widow_control = WIDOW_CONTROL
    if KEEP_TOGETHER:
        pf.keep_together = True
    if indent_chars:
        pPr = p._p.get_or_add_pPr()
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind"); pPr.append(ind)
        ind.set(qn("w:firstLineChars"), str(int(indent_chars * 100)))
        ind.set(qn("w:firstLine"), str(int(indent_chars * BODY_SIZE * 20)))
    return p


def set_border_bottom(p, color_hex, width_pt=0.5, space=0):
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(int(width_pt * 8)))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color_hex)
    borders.append(bottom)
    pPr.append(borders)


def add_rule(doc, recto=True, width_cm=None, color=None, thickness=None):
    """标题下的横线：零高度细线，宽 RULE_W、黑色。奇数页右对齐、偶数页左对齐（镜像）。"""
    text_w_cm = (PAGE_W - M_LEFT - M_RIGHT) / 10.0   # 版心宽 cm
    width = RULE_W if width_cm is None else min(max(0,text_w_cm),width_cm)
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(1)
    if recto:
        pf.left_indent = Cm(text_w_cm - width)    # 右对齐：左缩进限宽
    else:
        pf.right_indent = Cm(text_w_cm - width)   # 左对齐：右缩进限宽
    set_border_bottom(p, RULE_COLOR if color is None else color, RULE_PT if thickness is None else thickness)
    R(p, "", size=1)
    return p


def add_chapter_rule(doc):
    """章节名下面的居中下划线：宽 CHAPTER_RULE_W、左右等距缩进使其居中。"""
    text_w_cm = (PAGE_W - M_LEFT - M_RIGHT) / 10.0
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(1)
    indent = Cm((text_w_cm - CHAPTER_RULE_W) / 2)
    pf.left_indent = indent
    pf.right_indent = indent
    set_border_bottom(p, RULE_COLOR, CHAPTER_RULE_PT)
    R(p, "", size=1)
    return p


def deco_x(recto):
    """装饰矩形的水平坐标（镜像、贴外侧）：奇数页(recto=右页)外侧在右→色块在右；偶数页(verso=左页)外侧在左→色块在左。"""
    page_w_pt = PAGE_W * 72 / 25.4
    if recto:
        return page_w_pt - DECO_X - DECO_W   # 右侧：右边缘距纸边 DECO_X
    return DECO_X                             # 左侧：左边缘距纸边 DECO_X


def add_deco_rect(p, x_pt, y_pt, w_pt, h_pt, fill_hex):
    """在页面绝对位置画一个填充矩形（锚定在 p 段落，相对页面定位，置于文字下方）"""
    offset = page_inset() * 72 / 25.4   # 出血时坐标整体偏移一个出血量，保持和文字的相对位置
    x_pt += offset
    y_pt += offset
    vml = ('<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
           'xmlns:v="urn:schemas-microsoft-com:vml" '
           'xmlns:o="urn:schemas-microsoft-com:office:office">'
           '<v:rect id="deco" o:allowincell="f" '
           f'style="position:absolute;margin-left:{x_pt:.1f}pt;margin-top:{y_pt:.1f}pt;'
           f'width:{w_pt}pt;height:{h_pt}pt;'
           'z-index:-251658240;'
           'mso-position-horizontal-relative:page;mso-position-vertical-relative:page" '
           f'fillcolor="#{fill_hex}" stroked="f"/>'
           '</w:pict>')
    run = p.add_run()
    run._r.append(parse_xml(vml))


def add_page_background(sec, color_hex):
    """给这一节的所有页面加整页底色：在页眉段落里锚定 VML 矩形，相对页面定位、置于文字下方。
    奇数页、偶数页页眉各放一份（开奇偶页眉后篇章页可能落在偶数页）。"""
    w_pt = (PAGE_W + 2 * page_inset()) * 72 / 25.4 + 16
    h_pt = (PAGE_H + 2 * page_inset()) * 72 / 25.4 + 16
    for hdr in (sec.header, sec.even_page_header):
        p = hdr.paragraphs[0]
        vml = (
            '<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:v="urn:schemas-microsoft-com:vml" '
            'xmlns:o="urn:schemas-microsoft-com:office:office">'
            '<v:rect id="pagebg" o:allowincell="f" '
            f'style="position:absolute;margin-left:-8pt;margin-top:-8pt;'
            f'width:{w_pt:.1f}pt;height:{h_pt:.1f}pt;'
            'z-index:-251658240;'
            'mso-position-horizontal-relative:page;mso-position-vertical-relative:page" '
            f'fillcolor="#{color_hex}" stroked="f"/>'
            '</w:pict>'
        )
        run = p.add_run()
        run._r.append(parse_xml(vml))


def _crop_rect(p, x_pt, y_pt, w_pt, h_pt, color_hex, idx):
    """在页面绝对位置画一个细长矩形（用作角线的一段）。"""
    vml = ('<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
           'xmlns:v="urn:schemas-microsoft-com:vml" '
           'xmlns:o="urn:schemas-microsoft-com:office:office">'
           f'<v:rect id="crop{idx}" o:allowincell="f" '
           f'style="position:absolute;margin-left:{x_pt:.2f}pt;margin-top:{y_pt:.2f}pt;'
           f'width:{w_pt:.2f}pt;height:{h_pt:.2f}pt;'
           'z-index:251658240;'
           'mso-position-horizontal-relative:page;mso-position-vertical-relative:page" '
           f'fillcolor="#{color_hex}" stroked="f"/>'
           '</w:pict>')
    run = p.add_run()
    run._r.append(parse_xml(vml))


def add_print_margin(sec):
    """Keep the external marks area white, above page artwork."""
    m = PRINT_MARGIN_MM
    if m <= 0:
        return
    w, h = PAGE_W + 2*page_inset(), PAGE_H + 2*page_inset()
    strips = ((0,0,w,m),(0,h-m,w,m),(0,0,m,h),(w-m,0,m,h))
    headers=(sec.header,sec.even_page_header)+((sec.first_page_header,) if sec.different_first_page_header_footer else ())
    for hdr in headers:
        for index, (x,y,width,height) in enumerate(strips):
            _crop_rect(hdr.paragraphs[0], x*72/25.4, y*72/25.4, width*72/25.4, height*72/25.4, 'FFFFFF', 'margin'+str(index))


def add_crop_marks(sec):
    """每页四角加裁切角线（供印刷裁切定位）：每条线=细黑线压在粗白线(挖空)上。
    坐标按参考书《秀茹的一生》角线实测：距成品边 10/13mm、黑 0.1mm 白 0.5mm。"""
    if not CROP_MARKS:
        return
    W, H = PAGE_W + 2*page_inset(), PAGE_H + 2*page_inset()
    inset, margin = page_inset(), PRINT_MARGIN_MM
    lines = []
    for right in (False, True):
        for bottom in (False, True):
            x, y = (W-inset if right else inset), (H-inset if bottom else inset)
            lines.append((W-margin if right else 0, y, W if right else margin, y))
            lines.append((x, H-margin if bottom else 0, x, H if bottom else margin))
    M = 72 / 25.4   # 毫米 → 磅
    idx = 0
    headers=(sec.header,sec.even_page_header)+((sec.first_page_header,) if sec.different_first_page_header_footer else ())
    for hdr in headers:
        p = hdr.paragraphs[0]
        for (x1, y1, x2, y2) in lines:
            if abs(y2 - y1) < 1e-6:   # 横线
                x0, y0, L = min(x1, x2), y1, abs(x2 - x1)
                idx += 1; _crop_rect(p, x0 * M, (y0 - CROP_WHITE_W / 2) * M, L * M, CROP_WHITE_W * M, "FFFFFF", idx)
                idx += 1; _crop_rect(p, x0 * M, (y0 - CROP_BLACK_W / 2) * M, L * M, CROP_BLACK_W * M, "000000", idx)
            else:                      # 竖线
                x0, y0, L = x1, min(y1, y2), abs(y2 - y1)
                idx += 1; _crop_rect(p, (x0 - CROP_WHITE_W / 2) * M, y0 * M, CROP_WHITE_W * M, L * M, "FFFFFF", idx)
                idx += 1; _crop_rect(p, (x0 - CROP_BLACK_W / 2) * M, y0 * M, CROP_BLACK_W * M, L * M, "000000", idx)


def add_textbox(doc, text, width_cm=INTRO_BOX_W, size=INTRO_SIZE, line=1.0, font=None):
    """插入一个居中的无边框文本框，框内文字左对齐（用于章节页引言等）。"""
    font = font or F_BODY
    if not text:
        return
    if width_cm is None:
        width_cm = (PAGE_W - M_LEFT - M_RIGHT) / 10.0
    w_emu = int(width_cm * 360000)          # 1 cm = 360000 EMU
    # 每行能放几个汉字：按 1.4 倍字号宽保守估算（含框内边距），避免框高不够把文字截断
    cpl = max(1, int(width_cm / (size * 0.05)))
    lines = max(1, math.ceil(len(text) / cpl))
    # 高度：每行按 1.8 倍字号高，再多留 1 行余量（框无边框，多余高度不可见）
    h_emu = int((lines + 1) * size * 1.8 * line * 12700)   # 1 pt = 12700 EMU
    h_emu = max(h_emu, int(2.0 * 360000))
    sz = str(int(size * 2))
    p = doc.add_paragraph()
    set_para(p, CENTER, 0, 0, 1.0)
    r = p.add_run()
    xml = (
        '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{w_emu}" cy="{h_emu}"/>'
        '<wp:docPr id="1" name="文本框"/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>'
        '</wps:spPr><wps:txbx><w:txbxContent>'
        f'<w:p><w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="240" w:lineRule="atLeast"/></w:pPr>'
        f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="{html.escape(font, quote=True)}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        f'<w:t xml:space="preserve">{html.escape(text)}</w:t></w:r></w:p>'
        '</w:txbxContent></wps:txbx>'
        '<wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"/>'
        '</wps:wsp></a:graphicData></a:graphic>'
        '</wp:inline></w:drawing>'
    )
    r._r.append(parse_xml(xml))


def _img_block(p, w_pt, h_pt, left_pt, fill_hex):
    """在图片段落里锚定一个色块矩形：衬在图片底下、随段落流动（相对版心/段落定位）。"""
    blk_w = w_pt * IMG_BLOCK_SIZE
    blk_h = h_pt * IMG_BLOCK_SIZE
    blk_left = left_pt - IMG_BLOCK_EXPOSE
    blk_top = h_pt * (1 - IMG_BLOCK_SIZE) + IMG_BLOCK_EXPOSE
    vml = ('<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
           'xmlns:v="urn:schemas-microsoft-com:vml" '
           'xmlns:o="urn:schemas-microsoft-com:office:office">'
           '<v:rect id="imgblk" o:allowincell="f" '
           f'style="position:absolute;margin-left:{blk_left:.1f}pt;margin-top:{blk_top:.1f}pt;'
           f'width:{blk_w:.1f}pt;height:{blk_h:.1f}pt;'
           'z-index:-251658240;'
           'mso-position-horizontal-relative:margin;mso-position-vertical-relative:paragraph" '
           f'fillcolor="#{fill_hex}" stroked="f"/>'
           '</w:pict>')
    run = p.add_run()
    run._r.append(parse_xml(vml))


def _img_line(p, left_pt, y0, y1, x_end, color_hex):
    """图注引线：竖线（left_pt, y0→y1）+ 横线（left_pt→x_end, 高 y1），L 形折线连到图注。"""
    vml = ('<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
           'xmlns:v="urn:schemas-microsoft-com:vml" '
           'xmlns:o="urn:schemas-microsoft-com:office:office">'
           f'<v:line id="imgline" from="{left_pt:.1f}pt,{y0:.1f}pt" to="{left_pt:.1f}pt,{y1:.1f}pt" '
           f'style="position:absolute;z-index:251658240;'
           'mso-position-horizontal-relative:margin;mso-position-vertical-relative:paragraph" '
           f'strokecolor="#{color_hex}" strokeweight="0.5pt"/>'
           f'<v:line id="imgline2" from="{left_pt:.1f}pt,{y1:.1f}pt" to="{x_end:.1f}pt,{y1:.1f}pt" '
           f'style="position:absolute;z-index:251658240;'
           'mso-position-horizontal-relative:margin;mso-position-vertical-relative:paragraph" '
           f'strokecolor="#{color_hex}" strokeweight="0.5pt"/>'
           '</w:pict>')
    run = p.add_run()
    run._r.append(parse_xml(vml))


def image_max_width_cm():
    extension=max(0,min(IMG_SIDE_EXTEND,M_LEFT-2,M_RIGHT-2))
    return min((PAGE_W-4)/10,(IMAGE_MAX_W or (PAGE_W-M_LEFT-M_RIGHT)/10)*IMG_MAX_W_RATIO+extension*2/10)


def image_layout_size(path, max_width_cm):
    """返回图片按 max_width_cm 缩放后的 (宽度cm, 宽度pt, 高度pt)。"""
    native_cm = None
    px_w = px_h = None
    try:
        from PIL import Image
        with Image.open(path) as im:
            px_w, px_h = im.size
            dpi = im.info.get("dpi", (96, 96)) or (96, 96)
            dpi_x = dpi[0] or 96
        native_cm = px_w / dpi_x * 2.54
    except Exception:
        native_cm = None
    w_cm = native_cm if (not IMG_ALLOW_UPSCALE and native_cm is not None and native_cm <= max_width_cm) else max_width_cm
    if px_w and px_h:
        w_cm = min(w_cm, (PAGE_H-M_TOP-M_BOT)*.82/10 * px_w/px_h)
    w_pt = w_cm * 28.3465
    h_pt = w_pt * (px_h / px_w) if (px_w and px_h) else w_pt * 0.75
    return w_cm, w_pt, h_pt


def image_total_height(path, caption, max_width_cm):
    """一张图（图 + 图注 + 段距）在正文里占的总高度（磅），用于判断一页能放几张。"""
    _, w_pt, h_pt = image_layout_size(path, max_width_cm)
    extra = IMG_AFTER
    if caption:
        caption_width = w_pt - (min(12, w_pt*.2) + CAPTION_SIZE if IMG_LINE_ON else 0)
        lines = max(1, math.ceil(len(caption) * CAPTION_SIZE / max(1, caption_width)))
        extra += lines * CAPTION_SIZE * 1.6
        if IMG_LINE_ON:
            extra += max(0, IMG_LEADER_LENGTH-CAPTION_SIZE*.8)
    return h_pt + extra


def add_caption_run(paragraph, text):
    """Give captions explicit natural spacing, independent of document defaults."""
    ppr = paragraph._p.get_or_add_pPr()
    for name in ("autoSpaceDE", "autoSpaceDN", "adjustRightInd", "snapToGrid"):
        element = OxmlElement("w:" + name)
        element.set(qn("w:val"), "0")
        ppr.append(element)
    run = R(paragraph, text, cn=F_BODY, size=CAPTION_SIZE)
    rpr = run._r.get_or_add_rPr()
    fonts = rpr.rFonts
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn("w:"+name), F_BODY)
    for name in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn("w:"+name), None)
    for name, value in (("spacing", "0"), ("w", "100"), ("kern", "0"), ("snapToGrid", "0")):
        element = OxmlElement("w:" + name)
        element.set(qn("w:val"), value)
        rpr.append(element)
    return run


def caption_no_orphans(text):
    """Keep plain caption text; native Word kinsoku handles punctuation wrapping.

    Invisible joiners can trigger fallback fonts and uneven glyph spacing.
    """
    text = re.sub(r"[\u200b\u200c\u200d\u2060\ufeff]", "", str(text))
    return re.sub(r"[\t\u00a0\u3000 ]+", " ", text).strip()


_WORD_IMAGE_CACHE = None


@contextlib.contextmanager
def image_source_cache():
    """Reuse normalized images across pagination passes without holding pixels in RAM."""
    global _WORD_IMAGE_CACHE
    previous = _WORD_IMAGE_CACHE
    with tempfile.TemporaryDirectory(prefix='word-images-') as directory:
        _WORD_IMAGE_CACHE = ({}, directory)
        try:
            yield
        finally:
            _WORD_IMAGE_CACHE = previous


def word_image_source(path):
    if _WORD_IMAGE_CACHE is None:
        return _word_image_source(path)
    cache, directory = _WORD_IMAGE_CACHE
    stat = os.stat(path)
    key = (os.path.abspath(path), stat.st_size, stat.st_mtime_ns)
    if key not in cache:
        source = _word_image_source(path)
        if hasattr(source, 'getvalue'):
            target = os.path.join(directory, str(len(cache)) + '.image')
            with open(target, 'wb') as stream:
                stream.write(source.getvalue())
            source = target
        cache[key] = source
    return cache[key]


def _word_image_source(path):
    """Keep supported images intact; normalize browser-only formats in memory."""
    from docx.image.image import Image as WordImage
    try:
        WordImage.from_file(path)
        return path
    except FileNotFoundError:
        raise RuntimeError('找不到插图：' + str(path)) from None
    except Exception:
        try:
            from PIL import Image, ImageOps
            with Image.open(path) as image:
                jpeg = image.format == 'JPEG'
                image = ImageOps.exif_transpose(image)
                image = image.convert('RGBA' if 'A' in image.getbands() or 'transparency' in image.info else 'RGB')
                output = io.BytesIO()
                if jpeg and image.mode == 'RGB':
                    image.save(output, format='JPEG', quality=95, dpi=(96, 96))
                else:
                    image.save(output, format='PNG', dpi=(96, 96))
            output.seek(0)
            WordImage.from_file(output)
            output.seek(0)
            return output
        except Exception as error:
            raise RuntimeError('Word 无法读取插图：' + str(path) +
                               '。请将该图片另存为 PNG 或 JPEG 后重新导入。详情：' + str(error)) from None


def word_image_details(path):
    """Use the same compatible source for sizing and inserting front-page images."""
    from docx.image.image import Image as WordImage
    source = word_image_source(path)
    image = WordImage.from_file(source)
    if hasattr(source, 'seek'):
        source.seek(0)
    return source, image.px_width, image.px_height


def add_image(doc, path, caption=None, max_width_cm=None, page_break=False):
    """插图：图片居中；图片底下可衬色块（IMG_BLOCK_*）；图注可加折线引线（IMG_LINE_*）。"""
    if max_width_cm is None:
        max_width_cm = image_max_width_cm()
    text_w_pt = (PAGE_W - M_LEFT - M_RIGHT) * 72 / 25.4
    w_cm, w_pt, h_pt = image_layout_size(path, max_width_cm)
    p = doc.add_paragraph()
    set_para(p, CENTER, 0, 0, 1.0)
    extension=max(0,min(IMG_SIDE_EXTEND,M_LEFT-2,M_RIGHT-2))
    p.paragraph_format.left_indent = Mm(-extension)
    p.paragraph_format.right_indent = Mm(-extension)
    p.paragraph_format.keep_together = False
    p.paragraph_format.keep_with_next = False
    if page_break:
        p.paragraph_format.page_break_before = True
    r = p.add_run()
    r.add_picture(word_image_source(path), width=Cm(w_cm))
    left_pt = (text_w_pt - w_pt) / 2

    if IMG_BLOCK_ON:
        _img_block(p, w_pt, h_pt, left_pt,
                   str(IMG_BLOCK_COLOR) if IMG_BLOCK_COLOR else str(BOOK_COLOR))

    if caption:
        caption = caption_no_orphans(caption)
        p.paragraph_format.keep_with_next = True   # 图片与图注同页，不分开
        if IMG_LINE_ON:
            # Fixed leader column plus one em gap; continuation lines align with text.
            short_line = min(12, w_pt * 0.2)
            text_start = left_pt + short_line + CAPTION_SIZE
            pc = doc.add_paragraph()
            set_para(pc, LEFT, max(0, IMG_LEADER_LENGTH-CAPTION_SIZE*.8), IMG_AFTER, max(1.01, CAPTION_SIZE * 1.6))
            pc.paragraph_format.keep_with_next = False
            pc.paragraph_format.keep_together = False
            pc.paragraph_format.left_indent = Pt(text_start)
            pc.paragraph_format.right_indent = Pt(left_pt)
            pc.paragraph_format.first_line_indent = Pt(0)
            # Anchor to the image paragraph with nonnegative coordinates. Word
            # may normalize negative endpoints on a caption-anchored VML line.
            _img_line(p, left_pt, h_pt, h_pt + IMG_LEADER_LENGTH,
                      left_pt + short_line,
                      str(IMG_LINE_COLOR) if IMG_LINE_COLOR else "000000")
            kinsoku=OxmlElement("w:kinsoku");kinsoku.set(qn("w:val"),"1")
            pc._p.get_or_add_pPr().append(kinsoku)
            pc.paragraph_format.widow_control=True
            add_caption_run(pc, caption)
        else:
            pc = doc.add_paragraph()
            set_para(pc, CENTER, 0, IMG_AFTER, max(1.01, CAPTION_SIZE * 1.6))
            pc.paragraph_format.keep_with_next = False
            pc.paragraph_format.keep_together = False
            pc.paragraph_format.left_indent = Pt(left_pt)
            pc.paragraph_format.right_indent = Pt(left_pt)
            kinsoku=OxmlElement("w:kinsoku");kinsoku.set(qn("w:val"),"1")
            pc._p.get_or_add_pPr().append(kinsoku)
            pc.paragraph_format.widow_control=True
            add_caption_run(pc, caption)
    else:
        p.paragraph_format.space_after = Pt(IMG_AFTER)
    return p


NOTES = ["（这中间是不是接得有点突兀）",
         "（这里感觉缺了什么，但是又不知道怎么去连接得更好）"]
END_PUNCT = "。！？!?；;：:…，,、～~”」』）)"
PREFACE_KEYS = ("自序", "前言", "前沿", "序言", "代序", "写在前面")   # 单 # 开头 → 前言页（目录之前）
AFTERWORD_KEYS = ("后记", "跋")                              # 单 # 开头 → 后记页（正文之后）
IMG_RE = re.compile(r"^图片\s*[:：]\s*(.+)$")
CAP_RE = re.compile(r"^图片名\s*[:：]\s*(.+)$")
MD_IMG_RE = re.compile(r"^!\s*\[([^\]]*)\]\s*\(([^)]+)\)")   # ![图注](路径) 标准 Markdown 图片
SUB_RE = re.compile(r"^#####(?!#)\s*(?:小标题\s*[:：]?\s*)?(.+)$")


def clean_line(s):
    s = re.sub(r"~~.*?~~", "", s)
    for note in NOTES:
        s = s.replace(note, "")
    return s.strip()   # 保留 **，供正文「加粗+主题色」拆分使用


def _resolve_img(path, base_dir):
    """相对路径的图片按 .md 文件所在目录解析成绝对路径；绝对路径原样返回。"""
    if not path or base_dir is None or os.path.isabs(path):
        return path
    return os.path.normpath(os.path.join(base_dir, path))


def normalize_body_bold(lines):
    """Close and reopen emphasis at paragraph boundaries without editing the source."""
    marked = False
    result = []
    for s in lines:
        if not s or s in (ALT_OPEN, ALT_CLOSE):
            result.append(s)
            continue
        if s.startswith(("#", ">")) or IMG_RE.match(s) or MD_IMG_RE.match(s) or CAP_RE.match(s):
            marked = False
            result.append(s)
            continue
        before = marked
        if s.count("**") % 2:
            marked = not marked
        result.append(("**" if before else "") + s + ("**" if marked else ""))
    return result


def bind_signature_to_previous(paragraph):
    """Keep the signature block with the preceding paragraph's final lines."""
    previous = paragraph._p.getprevious()
    if previous is None or previous.tag != qn("w:p"):
        return
    if not any(node.text for node in previous.iter(qn("w:t"))):
        return
    from docx.text.paragraph import Paragraph
    prior = Paragraph(previous, paragraph._parent)
    prior.paragraph_format.keep_with_next = True
    prior.paragraph_format.widow_control = True
    paragraph.paragraph_format.keep_together = True


SIGNATURE_DATE_RE = re.compile(
    r'^(?:(?:写|记|作)?于\s*)?'
    r'(?:(?:\d{2,4}|[〇零一二三四五六七八九]{4})\s*年\s*(?:\d{1,2}|[一二三四五六七八九十]{1,3})\s*月'
    r'(?:\s*(?:\d{1,2}|[一二三四五六七八九十廿]{1,3})\s*[日号])?'
    r'|\d{4}\s*[-/.]\s*\d{1,2}(?:\s*[-/.]\s*\d{1,2})?)'
    r'(?:\s*[，,]?\s*(?:写于|记于|作于|于)\s*[^。！？；\n]+)?\s*[。.]?$')


def is_signature_date(value):
    import unicodedata
    text = unicodedata.normalize('NFKC', value.strip()).rstrip('\\').strip()
    for marker in ('**', '*', '{{'):
        end = '}}' if marker == '{{' else marker
        if text.startswith(marker) and text.endswith(end):
            text = text[len(marker):-len(end)].strip()
    return bool(SIGNATURE_DATE_RE.fullmatch(text))


def add_manuscript_table(doc, data):
    from markdown_tables import add_word_table
    return add_word_table(doc, data, sys.modules[__name__])


def normalize_alt_lines(lines, preserve_blocks=True):
    """Balance inline font markers per source line while carrying their state."""
    active = False
    result = []
    for text in lines:
        if text in (ALT_OPEN, ALT_CLOSE):
            active = text == ALT_OPEN if not preserve_blocks else False
            result.append(text if preserve_blocks else '')
            continue
        if not text:
            result.append(text)
            continue
        if text.startswith('#') or IMG_RE.match(text) or MD_IMG_RE.match(text) or CAP_RE.match(text):
            if text.startswith('#'):
                active = False
            result.append(text)
            continue
        before = active
        for token in re.findall(r'\{\{|\}\}', text):
            active = token == ALT_OPEN
        result.append((ALT_OPEN if before else '') + text + (ALT_CLOSE if active else ''))
    return result


def classify(lines, base_dir=None, poem=False):
    """把一篇文章的正文行分类成 items 列表：
    ('p', text) 正文段（可含 {{特殊字体}} 行内标记）  ('palt', text) 整段特殊字体（{{ }} 块内）  ('h', text) 小标题  ('num', text) 序号  ('img', (path, caption)) 插图
    poem=True 时改用诗歌规则：('h' 诗题) ('meta' 副题/日期) ('poem' 诗句) ('stanza' 诗节分隔)"""
    if poem:
        return _classify_poem(lines, base_dir)
    ls = normalize_alt_lines(normalize_body_bold([clean_line(s) for s in lines]))
    items, m, k = [], len(ls), 0
    in_alt = False   # 是否处在「连续多段特殊字体」块内（由单独成行的 {{ / }} 开关）
    last_body_line = -2

    def append_body(kind, text, index):
        nonlocal last_body_line
        text = re.sub(r'\\$', '', text)
        if (index == last_body_line + 1 and (not BODY_EACH_LINE or ls[index-1].endswith('\\'))
                and items and items[-1][0] == kind):
            items[-1] = (kind, items[-1][1] + "\n" + text)
        else:
            items.append((kind, text))
        last_body_line = index

    def append_signature(text):
        items.append(('signature', re.sub(r'\\(?=\n|$)', '', text)))

    while k < m:
        s = ls[k]
        if not s:
            k += 1
            continue
        from markdown_quotes import read_quote
        quote = read_quote(ls, k)
        if quote is not None:
            text, k = quote
            if text:
                items.append(('quote', text))
            continue
        from markdown_tables import read_table
        table=read_table(ls,k)
        if table:
            value,k=table;items.append(('table',value));continue
        from manuscript_lists import list_item
        listed=list_item(s)
        if listed:
            items.append(listed);k+=1;continue
        following = k + 1
        while following < m and not ls[following]:
            following += 1
        def is_signature_name(value):
            return 1 <= len(value) <= 20 and not re.search(r"[。！？；：，、#*{}\[\]()]", value)
        if not in_alt and is_signature_date(s):
            # A date followed by a final name is one indivisible signature block.
            end = following + 1
            while end < m and not ls[end]:
                end += 1
            if (following < m and is_signature_name(ls[following])
                    and (end == m or ls[end].startswith('#'))):
                append_signature(s + "\n" + ls[following]); k = following + 1; continue
            append_signature(s); k += 1; continue
        if (not in_alt and following < m and is_signature_date(ls[following])
                and is_signature_name(s) and (k == 0 or not ls[k-1])):
            append_signature(s + "\n" + ls[following]); k = following + 1; continue
        if s == ALT_OPEN:      # 单独一行 {{ → 开启特殊字体块
            in_alt = True; k += 1; continue
        if s == ALT_CLOSE:     # 单独一行 }} → 结束特殊字体块
            in_alt = False; k += 1; continue
        secondary = re.match(r"^######(?!#)\s*(.+)$", s)
        if secondary:
            items.append(('h2', secondary.group(1).strip()))
            k += 1
            continue
        sm = SUB_RE.match(s)
        if sm:
            items.append(("h", sm.group(1).strip()))
            k += 1
            continue
        im = IMG_RE.match(s)
        if im:
            path = _resolve_img(im.group(1).strip(), base_dir)
            caption = None
            if k + 1 < m:
                cm = CAP_RE.match(ls[k + 1])
                if cm:
                    caption = cm.group(1).strip()
                    k += 1
            items.append(("img", (path, caption)))
            k += 1
            continue
        mdim = MD_IMG_RE.match(s)
        if mdim:
            path = _resolve_img(mdim.group(2).strip(), base_dir)
            caption = mdim.group(1).strip() or None
            items.append(("img", (path, caption)))
            k += 1
            continue
        bullet = re.match(r"^-\s+(.+)$", s)
        if bullet:
            items.append(("li", bullet.group(1)))
            k += 1
            continue
        if in_alt:                       # 处在块内：整段用特殊字体（保留段内可能出现的 {{}} 也无妨）
            append_body("palt", s, k)
            if ALT_CLOSE in s:
                in_alt = False
            k += 1
            continue
        if "*" in s or (ALT_OPEN in s) or (ALT_CLOSE in s):
            append_body("p", s, k)
            k += 1
            continue
        if re.fullmatch(r"\d{1,2}", s):
            items.append(("num", s))
        else:
            append_body("p", s, k)
        k += 1
    return items


def _classify_poem(lines, base_dir=None):
    """诗歌分类：##### → 诗题(h)；「——xxx」副题、「xxxx年xx月」日期 → (meta)；
    普通行 → 诗句(poem)；空行 → 诗节分隔(stanza)。"""
    ls = normalize_alt_lines([clean_line(s) for s in lines], preserve_blocks=False)
    items, m, k = [], len(ls), 0
    while k < m:
        s = ls[k]
        from markdown_quotes import read_quote
        quote = read_quote(ls, k)
        if quote is not None:
            text, k = quote
            if text:
                items.append(('quote', text))
            continue
        if not s:
            k += 1
            while k < m and not ls[k]:
                k += 1
            # 空行只在「前面是诗句、后面还有非标题内容」时算诗节分隔
            if items and k < m and items[-1][0] == "poem" and not SUB_RE.match(ls[k]):
                items.append(("stanza", None))
            continue
        secondary = re.match(r"^######(?!#)\s*(.+)$", s)
        if secondary:
            items.append(('h2', secondary.group(1).strip()))
            k += 1
            continue
        sm = SUB_RE.match(s)
        if sm:
            items.append(("h", sm.group(1).strip()))
            k += 1
            continue
        im = IMG_RE.match(s)
        if im:
            path = _resolve_img(im.group(1).strip(), base_dir)
            caption = None
            if k + 1 < m:
                cm = CAP_RE.match(ls[k + 1])
                if cm:
                    caption = cm.group(1).strip()
                    k += 1
            items.append(("img", (path, caption)))
            k += 1
            continue
        mdim = MD_IMG_RE.match(s)
        if mdim:
            path = _resolve_img(mdim.group(2).strip(), base_dir)
            caption = mdim.group(1).strip() or None
            items.append(("img", (path, caption)))
            k += 1
            continue
        if re.fullmatch(r"\d{4}\s*年\s*\d{1,2}\s*月(\s*\d{1,2}\s*[日号])?", s):
            items.append(("meta", s))
        elif s.startswith("——") or s.startswith("--"):
            items.append(("meta", "——" + s.lstrip("-— ")))
        else:
            items.append(("poem", s))
        k += 1
    return items


def parse_volume_heading(label, index):
    # Keep the manuscript's divider name; an unnumbered heading stays unnumbered.
    match = re.match(r"^((?:第)?[一二三四五六七八九十百零〇两\d]+(?:部分|卷|篇|部)|(?:卷|篇|部)[一二三四五六七八九十百零〇两\d]+|[上中下](?:部分|卷|篇|部))[\s　|｜:：、.．—–-]*(.*)$", label)
    return {"id": index, "number": match[1] if match else "",
            "title": match[2] if match else label, "label": label}


def read_volume_intro(lines, start):
    """Read a volume's introduction without consuming its next heading."""
    intro_lines=[]
    while start < len(lines) and not re.match(r'^#{1,6}(?:\s|$)', lines[start].strip()):
        intro_lines.append(re.sub(r'^(?:>\s*)+', '', lines[start].strip()))
        start+=1
    while intro_lines and not intro_lines[0]:intro_lines.pop(0)
    while intro_lines and not intro_lines[-1]:intro_lines.pop()
    if intro_lines:
        intro_lines[0]=re.sub(r'^(?:\*\*|__)?(?:分篇引言|卷页引言|卷引言|篇引言|卷简介|篇简介|简介|引言|导语)(?:\*\*|__)?(?:\s*[:：]\s*|\s+|$)(?:\*\*|__)?\s*', '', intro_lines[0])
    return '\n'.join(intro_lines).strip() or None,start


def read_article_metadata(lines, start=0):
    next_line, author, year = start, '', ''
    while next_line < len(lines):
        line = lines[next_line].strip().strip('*').strip()
        if not line:
            next_line += 1
            continue
        ym = re.match(r'^年份\s*[:：]\s*(.*)$', line)
        am = re.match(r'^作者\s*[:：]?\s*(.*)$', line)
        if ym:
            year = ym[1].strip()
        elif am:
            author = am[1].strip()
        else:
            break
        next_line += 1
    return author, year, next_line


def parse_book(src=None):
    """读取源文件，解析出前言/后记/章节/文章。
    返回 dict：{"preface": str|None, "afterword": str|None,
                "chapters": [{"title": str|None, "intro": str|None, "articles": [...]}]}"""
    src = src or SRC
    src_dir = os.path.dirname(os.path.abspath(src))
    with open(src, encoding="utf-8") as source:
        raw = source.read().split("\n")
    n = len(raw)
    preface, afterword = [], []
    title_page, title_page_title = [], None
    preface_title = afterword_title = None
    chapters, volumes, appendices, endmatter_order = [], [], [], []
    volume = None
    i = 0
    while i < n:
        s = raw[i].strip()
        marked=re.match(r'^(#{1,4})\s+(?:\*\*)?(附[\s　]*[录錄].*?)(?:\*\*)?$',s)
        if marked:
            s=marked[1]+' '+re.sub(r'^附[\s　]*[录錄]','附录',marked[2])
        s = re.sub(r'^#{2,4}\s+((?:后记|跋)(?:[\s:：、—–-].*)?)$', r'# \1', s)
        if not s:
            i += 1
            continue
        if re.fullmatch(r'#{1,4}\s+本章小结\s*', s):
            body = []
            i += 1
            while i < n and not re.match(r'^#{1,4}(?:\s|$)', raw[i].strip()):
                body.append(raw[i].strip())
                i += 1
            if not chapters:
                chapters.append({'title': None, 'intro': None, 'volume': volume, 'articles': []})
            chapters[-1].setdefault('summaries', []).append({'title': '本章小结', 'text': '\n'.join(body)})
            continue
        appendix = re.match(r'^(#{1,4})\s+((?:附录|致谢|彩蛋(?:篇)?(?=[\s|｜:：、—–-]|$)).*)$', s)
        if appendix:
            title, body = appendix.group(2).strip(), []
            level = len(appendix.group(1))
            i += 1
            while i < n:
                line = raw[i].strip()
                heading = re.match(r'^(#{1,6})(?:\s|$)', line)
                if heading and (len(heading.group(1)) <= level or re.match(r'^#{1,4}\s+(?:后记|跋|彩蛋篇|彩蛋)(?:[\s|｜:：、—–-]|$)', line) or re.match(r'^#{1,4}\s+(?:致谢|附录(?:[一二三四五六七八九十百零〇两0-9A-Za-z\s:：、]|$))', line)):
                    break
                body.append(line)
                i += 1
            endmatter_order.append({'kind': 'appendix', 'index': len(appendices)})
            appendices.append({'title':title, 'text':'\n'.join(body).strip(), 'intro':'', 'articles':[], 'presentation':'afterword'} if title.startswith('彩蛋') else parse_appendix(title, body, src_dir))
            continue
        # 前言/自序/序言/代序/写在前面 与 后记/跋（单 # 开头，且不是 ## 或 ### 或 ####）
        if s.startswith("# ") and not s.startswith("##"):
            kind = s.lstrip("#").strip()
            heading_kind = next((key for key in PREFACE_KEYS + AFTERWORD_KEYS if kind.startswith(key)), re.split(r"[:：\s—–-]+", kind, maxsplit=1)[0])
            if heading_kind == "扉页" or (not chapters and preface_title is None and title_page_title is None and heading_kind not in PREFACE_KEYS + AFTERWORD_KEYS):
                target = title_page
                title_page_title = re.sub(r"^扉页\s*[:：]\s*", "", kind)
            elif heading_kind in PREFACE_KEYS:
                target = preface
                preface_title = kind[len(heading_kind):].lstrip(" \t　:：、—–-") or ("前言" if heading_kind == "前沿" else heading_kind)
            elif heading_kind in AFTERWORD_KEYS:
                target, afterword_title = afterword, kind
                if not any(item['kind'] == 'afterword' for item in endmatter_order):
                    endmatter_order.append({'kind': 'afterword'})
            elif not chapters and preface_title is None and title_page_title is not None:
                target, preface_title = preface, kind
            else:
                target = None
            i += 1
            if target is None:
                continue
            while i < n and not re.match(r"^#{1,4}(?:\s|$)", raw[i].strip()):
                if raw[i].strip() or target is not title_page:
                    target.append(raw[i].strip())
                i += 1
            continue
        # 卷用二级标题表示，章节编号不因新卷而重置。
        if re.match(r"^##\s+", s):
            volume = parse_volume_heading(re.sub(r"^##\s+", "", s).strip(), len(volumes))
            volume['intro'],i=read_volume_intro(raw,i+1)
            volumes.append(volume)
            continue
        # 章节（### 且不是 ####）
        if s.startswith("###") and not s.startswith("####"):
            title = s.lstrip("#").strip()
            j = i + 1
            intro_lines = []
            while j < n and not re.match(r"^#{1,6}(?:\s|$)", raw[j].strip()):
                intro_lines.append(re.sub(r"^(?:>\s*)+", "", raw[j].strip()))
                j += 1
            while intro_lines and not intro_lines[0]: intro_lines.pop(0)
            while intro_lines and not intro_lines[-1]: intro_lines.pop()
            if intro_lines:
                intro_lines[0] = re.sub(r"^(?:\*\*|__)?(?:章节引言|章节简介|简介|引言|导语)(?:\*\*|__)?\s*[:：]?\s*(?:\*\*|__)?\s*", "", intro_lines[0])
            intro = "\n".join(intro_lines).strip() or None
            chapters.append({"title": title, "intro": intro, "volume": volume, "articles": []})
            i = j
            continue
        # 文章（####）
        if re.match(r"^####(?:\s|$)", s):
            title = re.sub(r"^标题\s*[:：]\s*", "", s.lstrip("#").strip()).strip()
            author, year, j = read_article_metadata(raw, i + 1)
            body = []
            while j < n:
                sj = raw[j].strip()
                # 小标题(#####)属于文章内容；遇到 # / ## / ### / #### 才算文章结束
                if sj.startswith("#") and not sj.startswith("#####"):
                    break
                body.append(sj)
                j += 1
            # 「诗歌：」标记：整篇按诗歌排版（每首诗一页、诗句居中）
            if title == '本章小结' and chapters:
                chapters[-1].setdefault('summaries', []).append({'title': title, 'text': '\n'.join(body)})
                i = j
                continue
            poem = False
            body2 = []
            for ln in body:
                if re.fullmatch(r"诗歌\s*[:：]?\s*", ln):
                    poem = True
                else:
                    body2.append(ln)
            art = {"title": title, "author": author, "year": year, "poem": poem,
                   "items": classify(body2, base_dir=src_dir, poem=poem)}
            if chapters and chapters[-1].get("volume") is volume:
                chapters[-1]["articles"].append(art)
            else:
                chapters.append({"title": None, "intro": None, "volume": volume, "articles": [art]})
            i = j
            continue
        i += 1
    return {
        "title_page": "\n".join(title_page) if title_page else None,
        "title_page_title": title_page_title,
        "preface": "\n".join(preface).strip() if preface else None,
        "preface_title": preface_title,
        "afterword": "\n".join(afterword).strip() if afterword else None,
        "afterword_title": afterword_title,
        "chapters": chapters,
        "volumes": volumes,
        "appendices": appendices,
        "endmatter_order": endmatter_order,
    }


def parse_appendix(title, lines, base_dir=None):
    intro, articles = [], []
    current = None
    for line in lines:
        heading = re.match(r'^####\s+(.+)$', line)
        if heading:
            current = {'title': heading.group(1).strip(), 'lines': []}
            articles.append(current)
        else:
            (current['lines'] if current is not None else intro).append(line)
    for article in articles:
        body = article.pop('lines')
        author, year, next_line = read_article_metadata(body)
        article.update(author=author, year=year, poem=False, items=classify(body[next_line:], base_dir=base_dir))
    normalize = lambda values: '\n'.join(re.sub(r'^#{1,4}\s+', '##### ', value) for value in values).strip()
    return {'title': title, 'text': normalize(lines), 'intro': normalize(intro), 'articles': articles}


def endmatter_entries(data):
    """Return back matter in manuscript order; support older saved data too."""
    entries = {}
    if data.get('afterword') is not None:
        entries['afterword'] = {'title': data['afterword_title'], 'text': data['afterword'], 'key': '__book_afterword__'}
    for index, item in enumerate(data.get('appendices', [])):
        entries['appendix'+str(index)] = dict(item, key='__book_appendix_{}__'.format(index))
        for ai, article in enumerate(item.get('articles', [])):
            article['toc_key'] = '__book_appendix_{}_article_{}__'.format(index, ai)
    result = []
    for item in data.get('endmatter_order', []):
        key = 'afterword' if item['kind'] == 'afterword' else 'appendix'+str(item['index'])
        if key in entries:
            result.append(entries.pop(key))
    return result + list(entries.values())


# ---------------- 组装文档 ----------------
def new_doc():
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(BODY_SIZE)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), F_BODY)
    settings = doc.settings.element
    mm = OxmlElement("w:mirrorMargins")                    # 镜像页边距：左/右边距变内/外侧
    settings.insert_element_before(mm, "w:proofState", "w:defaultTabStop", "w:evenAndOddHeaders", "w:updateFields")
    doc.settings.odd_and_even_pages_header_footer = True   # 奇偶页用不同页眉
    uf = OxmlElement("w:updateFields"); uf.set(qn("w:val"), "true"); settings.append(uf)
    sec = doc.sections[0]
    # 页面 = 成品尺寸 + 四周出血；边距也同步外扩一个出血量，正文相对裁切线位置不变
    sec.page_width = Mm(PAGE_W + 2 * page_inset()); sec.page_height = Mm(PAGE_H + 2 * page_inset())
    sec.top_margin = Mm(M_TOP + page_inset()); sec.bottom_margin = Mm(M_BOT + page_inset())
    sec.left_margin = Mm(M_LEFT + page_inset()); sec.right_margin = Mm(M_RIGHT + page_inset())
    sec.header_distance = Mm(HEADER_DIST + page_inset())
    sec.footer_distance = Mm(15 + page_inset())
    for g in sec._sectPr.findall(qn("w:docGrid")):
        sec._sectPr.remove(g)
    return doc, sec


def setup_header(sec, chapter=None, pad=None):
    """页眉：奇数页=章节名+页码（靠右，右侧是奇数页的外侧）；偶数页=书名+页码（靠左，左侧是偶数页的外侧）。
    chapter：章节标题（如「第二章 大家眼中的你」），奇数页第一行显示它；无章节时退回书名。"""
    # 奇数页页眉（默认页眉）：放在页面右侧，显示章节名
    odd = sec.header
    odd.is_linked_to_previous = False
    hp1 = odd.paragraphs[0]
    set_para(hp1, RIGHT, 0, 0, 1.0)
    R(hp1, chapter if chapter else BOOK_NAME, cn=F_HEAD, size=HEAD_SIZE)
    hp2 = odd.add_paragraph()
    set_para(hp2, RIGHT, 0, 0, 1.0)
    add_page_field(hp2, NUM_SIZE, F_NUM, underline=True, pad=pad)
    # 偶数页页眉：放在页面左侧，显示书名
    even = sec.even_page_header
    even.is_linked_to_previous = False
    ep1 = even.paragraphs[0]
    set_para(ep1, LEFT, 0, 0, 1.0)
    R(ep1, BOOK_NAME, cn=F_HEAD, size=HEAD_SIZE)
    ep2 = even.add_paragraph()
    set_para(ep2, LEFT, 0, 0, 1.0)
    add_page_field(ep2, NUM_SIZE, F_NUM, underline=True, pad=pad)


def clear_header(sec):
    """清空这一节的页眉（奇数页+偶数页都置空），用于暗码页（不显示页码）。"""
    sec.header.is_linked_to_previous = False
    sec.even_page_header.is_linked_to_previous = False


def add_book_section(doc, start_type):
    """Start a section, restoring normal geometry after a picture-page run."""
    pending = getattr(doc.part, '_picture_normal_top', None)
    section = doc.add_section(start_type)
    if pending is not None:
        section.top_margin = pending
        del doc.part._picture_normal_top
    return section


def restore_picture_page(doc):
    if getattr(doc.part, '_picture_normal_top', None) is None:
        return False
    from docx.enum.section import WD_SECTION
    section = add_book_section(doc, WD_SECTION.NEW_PAGE)
    for node in list(section._sectPr.findall(qn('w:pgNumType'))):
        section._sectPr.remove(node)
    return True


def picture_page_items(doc, items):
    """Use real Word section geometry for consecutive images, not visual offsets."""
    from docx.enum.section import WD_SECTION
    mixed = any(kind != 'img' for kind, _ in items)
    index = 0
    while index < len(items):
        if items[index][0] != 'img':
            restore_picture_page(doc)
            yield items[index]
            index += 1
            continue
        end = index
        while end < len(items) and items[end][0] == 'img': end += 1
        if not mixed and end-index >= 2 and IMG_ONLY_PAGE_LIFT_LINES > 0:
            normal_top = doc.sections[-1].top_margin
            section = add_book_section(doc, WD_SECTION.NEW_PAGE)
            doc.part._picture_normal_top = normal_top
            requested = IMG_ONLY_PAGE_LIFT_LINES * BODY_LINE * 25.4/72
            section.top_margin = Mm(max(page_inset()+2, normal_top.mm-requested))
            for node in list(section._sectPr.findall(qn('w:pgNumType'))):
                section._sectPr.remove(node)
        for item in items[index:end]: yield item
        index = end


def protect_appendix_paragraph(paragraph, text):
    """Keep short appendix paragraphs intact without binding adjacent paragraphs."""
    import math
    chars_per_line = max(1, int((PAGE_W-M_LEFT-M_RIGHT)*72/25.4/max(1,BODY_SIZE)))
    lines = sum(max(1, math.ceil(len(line)/chars_per_line)) for line in str(text).split('\n'))
    paragraph.paragraph_format.widow_control = True
    if lines <= 6:
        paragraph.paragraph_format.keep_together = True


def build_article(doc, art, first, recto=True, anchor=None):
    if restore_picture_page(doc): first=True
    align = RIGHT if recto else LEFT   # 标题块镜像：奇数页靠右、偶数页靠左（贴外侧）
    for k in range(TITLE_TOP_LINES):
        sp = doc.add_paragraph()
        set_para(sp, LEFT, 0, 0, BODY_LINE)
        if not first and k == 0:
            sp.paragraph_format.page_break_before = True
        R(sp, "", size=BODY_SIZE)
    if art.get('appendix_article') and APPENDIX_LABEL_ON:
        label=doc.add_paragraph()
        set_para(label,align,0,4,APPENDIX_LABEL_SIZE*1.2)
        label.paragraph_format.keep_with_next=True
        label.paragraph_format.keep_together=True
        R(label,'【附录】',cn=F_BODY,size=APPENDIX_LABEL_SIZE,color=BOOK_COLOR)
    pt = doc.add_paragraph()
    set_para(pt, align, 0, 0, 1.0)
    R(pt, art["title"], cn=F_TITLE, size=fitted_title_size('article', art['title'], TITLE_SIZE))
    add_anchor(pt, anchor)   # 非打印书签用于整本书的最终页码校验
    if art.get('year'):
        pt.paragraph_format.keep_with_next = True
        rule=add_rule(doc,recto,width_cm=YEAR_RULE_W,color='231F20',thickness=YEAR_RULE_PT)
        rule.paragraph_format.space_before=Pt(max(0,YEAR_RULE_BEFORE-1))
        rule.paragraph_format.keep_with_next=True
        yp = doc.add_paragraph()
        set_para(yp, align, YEAR_RULE_AFTER, 0, YEAR_SIZE*1.2)
        yp.paragraph_format.keep_together = True
        yp.paragraph_format.keep_with_next = bool(art.get('author'))
        R(yp, art['year'], cn=F_YEAR, size=YEAR_SIZE, color=BOOK_COLOR, af=F_YEAR)

    if DECO_ON:
        add_deco_rect(pt, deco_x(recto), DECO_TOP, DECO_W, DECO_H, str(BOOK_COLOR))

    # 有作者才画标题下划线和作者名；没有作者就只留文章标题
    if art["author"]:
        if not art.get('year'):
            add_rule(doc, recto)
        pa = doc.add_paragraph()
        set_para(pa, align, 0, 0, 1.0)
        R(pa, art["author"], cn=F_AUTHOR, size=AUTHOR_SIZE, color=BOOK_COLOR)

    # 标题（含横线、作者名）到正文之间空行
    for _k in range(1 if art.get('year') and YEAR_BODY_GAP>0 else 0 if art.get('year') else TITLE_BODY_GAP_LINES):
        gp = doc.add_paragraph()
        set_para(gp, LEFT, 0, 0, YEAR_BODY_GAP if art.get('year') else BODY_LINE)
        R(gp, "", size=BODY_SIZE)

    if art.get("poem"):
        _render_poems(doc, art["items"])
        return

    page_h_pt = (PAGE_H - M_TOP - M_BOT) * 72 / 25.4
    img_max_w = image_max_width_cm()
    body_paragraph_start = len(doc.paragraphs)
    body_prose=[]
    for kind, text in picture_page_items(doc, art["items"]):
        if kind=='table':
            add_manuscript_table(doc,text);continue
        if kind == "img":
            path, caption = text
            # Word knows the actual remaining space; do not insert estimated breaks.
            add_image(doc, path, caption, img_max_w)
            continue
        p = doc.add_paragraph()
        if kind == "quote":
            add_quote_para(p, text)
        elif kind == "h2":
            add_secondary_subtitle(p, text)
        elif kind == "h":
            set_para(p, LEFT, 0, BODY_AFTER, BODY_LINE)
            p.paragraph_format.keep_with_next = True   # 小标题与下一段正文同页，不单独落在页尾
            add_subtitle(p, text)
        elif kind == "li":
            add_bullet_para(p, text)
        elif kind == 'list':
            add_list_para(p,text)
        elif kind == "signature":
            bind_signature_to_previous(p)
            set_para(p, RIGHT, 0, BODY_AFTER, BODY_LINE)
            p.paragraph_format.keep_together = True
            add_body_para(p, text, size=BODY_SIZE)
        elif kind == "p":
            set_para(p, JUSTIFY, 0, BODY_AFTER, BODY_LINE, indent_chars=BODY_INDENT)
            if art.get('appendix_article'):
                protect_appendix_paragraph(p, text)
            add_body_para(p, text)
            body_prose.append(p)
        elif kind == "palt":
            set_para(p, JUSTIFY, 0, BODY_AFTER, BODY_LINE, indent_chars=BODY_INDENT)
            if art.get('appendix_article'):
                protect_appendix_paragraph(p, text)
            add_body_para(p, text, alt_open=True)
            body_prose.append(p)
        else:  # num
            set_para(p, LEFT, 0, BODY_AFTER, BODY_LINE)
            R(p, text, cn=F_BODY, size=BODY_SIZE)

    if (anchor and WIDOW_CONTROL and not art.get('appendix_article') and body_prose
            and art['items'][-1][0] in ('p','palt')):
        add_anchor(doc.paragraphs[body_paragraph_start],anchor+'_bdy_start')
        add_anchor(body_prose[-1],anchor+'_bdy_end')
        for index,paragraph in enumerate(body_prose):
            add_anchor(paragraph,anchor+'_bdy_p_'+str(index))

    if (anchor and art.get('appendix_article') and len(doc.paragraphs) > body_paragraph_start
            and not any(kind in ('img', 'table', 'quote') for kind, _ in art['items'])):
        add_anchor(doc.paragraphs[body_paragraph_start], anchor+'_apx_body')
        add_anchor(doc.paragraphs[-1], anchor+'_apx_end')


def _render_poems(doc, items):
    """渲染诗歌：每个诗题(h)从第二首起另起一页；诗句居中、行距放宽；空行=诗节留白。"""
    first_poem = True
    stanza = False
    grouped = POEM_STYLE.startswith('版式二')
    line_count = 0
    for kind, text in items:
        if grouped and kind not in ('poem', 'stanza'):
            line_count = 0
            stanza = False
        if kind == 'quote':
            add_quote_para(doc.add_paragraph(), text)
            stanza = False
            continue
        if kind == "h2":
            add_secondary_subtitle(doc.add_paragraph(), text)
            continue
        if kind == "h":
            if not first_poem:
                for k in range(POEM_TOP_LINES):
                    sp = doc.add_paragraph()
                    set_para(sp, LEFT, 0, 0, BODY_LINE)
                    if k == 0:
                        sp.paragraph_format.page_break_before = True
                    R(sp, "", size=BODY_SIZE)
            p = doc.add_paragraph()
            set_para(p, CENTER, 0, POEM_TITLE_AFTER, 1.0)
            R(p, text, cn=F_TITLE, size=POEM_TITLE_SIZE)
            first_poem = False
            stanza = False
        elif kind == "meta":
            p = doc.add_paragraph()
            set_para(p, CENTER, 0, POEM_META_AFTER, 1.0)
            add_body_para(p, text, cn=F_BODY, size=POEM_META_SIZE)
            stanza = False
        elif kind == "poem":
            p = doc.add_paragraph()
            set_para(p, LEFT if grouped else CENTER, 0, 0, 20 if grouped else POEM_LINE)
            if grouped:
                p.paragraph_format.first_line_indent = Pt(0)
                snap = OxmlElement('w:snapToGrid')
                snap.set(qn('w:val'), '0')
                p._p.get_or_add_pPr().append(snap)
            if stanza or (grouped and line_count == 4):
                p.paragraph_format.space_before = Pt(20 if grouped else POEM_STANZA_GAP)
                line_count = 0
            line_count += 1
            add_body_para(p, text, cn=F_BODY, size=POEM_LINE_SIZE)
            stanza = False
        elif kind == "stanza":
            if not grouped:
                stanza = True
        elif kind == "img":
            path, caption = text
            add_image(doc, path, caption)
            stanza = False


def add_volume_background(section):
    add_page_background(section, str(BOOK_COLOR))


def add_volume_page(doc, volume, anchor=None):
    """One editable volume divider; section boundaries provide the page breaks."""
    number, title = volume.get('number', ''), volume.get('title', '')
    p = doc.add_paragraph()
    set_para(p, CENTER, 0, 18 if number and title else 0)
    p.paragraph_format.line_spacing = 1.5  # Multiple, not a fixed 1.5 pt line height.
    p.paragraph_format.keep_with_next = bool(number and title)
    p.paragraph_format.keep_together = True
    p.paragraph_format.space_before = Mm(max(0, PAGE_H * .30 - M_TOP))
    R(p, number or title, cn=F_CHAPTER_NUMBER if number else F_CHAPTER_TITLE,
      size=VOLUME_NUMBER_SIZE if number else VOLUME_TITLE_SIZE)
    add_anchor(p, anchor)
    if number and title:
        p = doc.add_paragraph()
        set_para(p, CENTER, 0, 0)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.keep_together = True
        R(p, volume["title"], cn=F_CHAPTER_TITLE, size=VOLUME_TITLE_SIZE)
    intro=volume.get('intro')
    if intro:
        p.paragraph_format.keep_with_next=True
        for index,line in enumerate(intro.split('\n')):
            ip=doc.add_paragraph()
            set_para(ip,CENTER,18 if index==0 else 0,6)
            ip.paragraph_format.line_spacing=1.5
            ip.paragraph_format.keep_together=True
            R(ip,line,cn=F_CHAPTER_INTRO,size=VOLUME_INTRO_SIZE)


CHAPTER1_RULE_ON = True


def chapter_intro_layout(title, intro):
    """Estimate natural paragraph height, then spend only spare height on top whitespace."""
    import math, unicodedata
    width = max(1, min(INTRO_BOX_W * 10, PAGE_W - M_LEFT - M_RIGHT))
    capacity = max(1, width * 72 / 25.4 / INTRO_SIZE)
    lines = [line.strip() for line in (intro or '').split('\n') if line.strip()]
    height = 0
    for line in lines:
        units = sum(1 if unicodedata.east_asian_width(ch) in ('W', 'F') else .55 for ch in line)
        height += max(1, math.ceil(units / capacity)) * INTRO_SIZE * 1.8 + 6
    title_units = sum(1 if unicodedata.east_asian_width(ch) in ('W', 'F') else .55 for ch in title)
    title_lines = max(1, math.ceil(title_units * CHAPTER_SIZE / max(1,(PAGE_W-M_LEFT-M_RIGHT)*72/25.4)))
    required = title_lines * CHAPTER_SIZE * 1.3 + 24 + height + 18
    available = (PAGE_H - M_TOP - M_BOT) * 72 / 25.4
    top = min(CHAPTER_TOP_LINES, max(0, int((available-required)/max(1,BODY_LINE)))) if intro else CHAPTER_TOP_LINES
    return top, width, lines


def add_chapter_page(doc, title, intro=None, anchor=None):
    """篇章页：章节名居中 + 居中下划线 +（可选）下方居中文本框。占一整页。
    换页由「节」的分页负责，这里不再加 page_break。
    anchor：用于最终页码校验的非打印书签。"""
    top_lines, intro_width, intro_lines = chapter_intro_layout(title, intro)
    for k in range(top_lines):
        sp = doc.add_paragraph()
        set_para(sp, LEFT, 0, 0, BODY_LINE)
        R(sp, "", size=BODY_SIZE)
    p = doc.add_paragraph()
    set_para(p, CENTER, 0, 0, 1.0)
    R(p, title, cn=F_CHAPTER_TITLE, size=CHAPTER_SIZE)
    add_anchor(p, anchor)
    if CHAPTER1_RULE_ON:
        add_chapter_rule(doc)
    chapter_items=classify((intro or '').split('\n'),base_dir=os.path.dirname(os.path.abspath(SRC)))
    images=[value for kind,value in chapter_items if kind=='img']
    if images:
        intro='\n'.join(str(value) for kind,value in chapter_items if kind!='img') or None
    if intro:
        # Ordinary paragraphs take their actual height in Word. A guessed inline
        # textbox height previously pushed the whole introduction to another page.
        p.paragraph_format.keep_with_next = True
        for paragraph in doc.paragraphs[-(2 if CHAPTER1_RULE_ON else 1):]:
            paragraph.paragraph_format.keep_with_next = True
        padding = max(0, (PAGE_W-M_LEFT-M_RIGHT-intro_width)/2)
        lines = [line.strip() for line in intro.split('\n') if line.strip()]
        for index, line in enumerate(lines):
            ip = doc.add_paragraph()
            set_para(ip, LEFT, 14 if index == 0 else 0, 6)
            ip.paragraph_format.line_spacing = 1.8
            ip.paragraph_format.left_indent = Mm(padding)
            ip.paragraph_format.right_indent = Mm(padding)
            ip.paragraph_format.first_line_indent = Pt(0)
            ip.paragraph_format.keep_together = True
            ip.paragraph_format.keep_with_next = index < len(lines)-1
            R(ip, line, cn=F_CHAPTER_INTRO, size=INTRO_SIZE)
    if images:
        from PIL import Image
        import math
        width=(PAGE_W-M_LEFT-M_RIGHT)*.7
        lines=math.ceil(len(intro or '')/max(1,INTRO_BOX_W*10/(INTRO_SIZE*25.4/72)))
        caption_height=sum(math.ceil(len(caption)*CAPTION_SIZE/max(1,width*72/25.4))*CAPTION_SIZE*1.4*25.4/72 for _,caption in images if caption)
        available=max(5,PAGE_H-M_TOP-M_BOT-caption_height-(top_lines*BODY_LINE+CHAPTER_SIZE*1.3+20+(BODY_LINE+28+lines*INTRO_SIZE*1.8 if intro else 0))*25.4/72-len(images)*6)
        for path,caption in images:
            source,iw,ih=word_image_details(path)
            scale=min(width/iw,available/len(images)/ih)
            ip=doc.add_paragraph()
            set_para(ip,CENTER,6*72/25.4,0,1.0)
            ip.add_run().add_picture(source,width=Mm(iw*scale),height=Mm(ih*scale))
            if caption:
                ip.paragraph_format.keep_with_next=True
                cp=doc.add_paragraph();set_para(cp,CENTER,0,0,CAPTION_SIZE*1.4)
                R(cp,caption,size=CAPTION_SIZE)


TITLE_PAGE_TOP_LINES = 4
TITLE_PAGE_ALIGN = CENTER
TITLE_PAGE_STYLE = '版式一：简洁文字'
TITLE_PAGE_REFERENCE_FONT = '华文行楷'
TITLE_PAGE_REFERENCE_LINES = ''
TITLE_PAGE_REFERENCE_BG = '#EEEEFF'
TITLE_PAGE_POSTER_FONT = '黑体'
TITLE_PAGE_POSTER_SIZE = 42
TITLE_PAGE_POSTER_COLOR = '#626262'


def add_title_page(doc, title, author="", size=24, text="", background_follows_theme=False):
    """独立扉页：书名与可选作者居中；页眉由调用方置空。"""
    if TITLE_PAGE_STYLE.startswith(('版式二','版式三')):
        from title_reference import add_reference_title_page
        return add_reference_title_page(__import__(__name__),doc,title,author,size,text)
    color = TITLE_PAGE_COLOR if TITLE_PAGE_COLOR is not None else BOOK_COLOR
    if background_follows_theme and TITLE_PAGE_COLOR is None:
        brightness=(BOOK_COLOR[0]*299+BOOK_COLOR[1]*587+BOOK_COLOR[2]*114)/1000
        color=RGBColor.from_string('20251C' if brightness>=160 else 'FFFFFF')
    p = doc.add_paragraph()
    # Place the title in the upper middle of the finished page.
    offset = max(0, TITLE_PAGE_TOP_LINES) * BODY_LINE
    p.alignment = TITLE_PAGE_ALIGN
    p.paragraph_format.space_before = Pt(offset)
    p.paragraph_format.space_after = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    R(p, title, cn=F_TITLE, size=size, color=color)
    if author:
        p = doc.add_paragraph()
        p.alignment = TITLE_PAGE_ALIGN
        p.paragraph_format.space_after = Pt(0)
        R(p, author, cn=F_AUTHOR, size=AUTHOR_SIZE, color=color)

    title_items=classify((text or '').split('\n'),base_dir=os.path.dirname(os.path.abspath(SRC)))
    title_images=[value for kind,value in title_items if kind=='img']
    if title_images:
        import math
        from PIL import Image
        width=(PAGE_W-M_LEFT-M_RIGHT)*.7
        text_lines=sum(math.ceil(len(str(value))/max(1,(PAGE_W-M_LEFT-M_RIGHT)*72/25.4/BODY_SIZE)) for kind,value in title_items if kind!='img')
        available=max(5,PAGE_H-M_TOP-M_BOT-(TITLE_PAGE_TOP_LINES*BODY_LINE+size*1.5+24+(AUTHOR_SIZE*1.5 if author else 0)+text_lines*BODY_LINE+len(title_images)*(12+CAPTION_SIZE*1.4))*25.4/72)
        for kind,value in title_items:
            if kind!='img':
                p=doc.add_paragraph();set_para(p,TITLE_PAGE_ALIGN,0,BODY_AFTER,BODY_LINE)
                add_body_para(p,str(value))
                for run in p.runs:run.font.color.rgb=color
                continue
            path,caption=value
            source,iw,ih=word_image_details(path)
            scale=min(width/iw,available/len(title_images)/ih)
            p=doc.add_paragraph();set_para(p,CENTER,12,0,1.0)
            p.add_run().add_picture(source,width=Mm(iw*scale),height=Mm(ih*scale))
            if caption:
                p.paragraph_format.keep_with_next=True
                cp=doc.add_paragraph();set_para(cp,CENTER,0,0,CAPTION_SIZE*1.4)
                R(cp,caption,size=CAPTION_SIZE,color=color)
    elif text:
        for line in text.split("\n"):
            if not line.strip(): continue
            p = doc.add_paragraph()
            set_para(p, TITLE_PAGE_ALIGN, 0, BODY_AFTER, BODY_LINE)
            R(p, line, cn=F_BODY, size=BODY_SIZE, color=color)


def add_front_page(doc, title, text, anchor=None):
    """前言/后记页：大标题居中（FRONT_SIZE 加粗），下面是正文段落。"""
    for k in range(FRONT_TOP_LINES):
        sp = doc.add_paragraph()
        set_para(sp, LEFT, 0, 0, BODY_LINE)
        R(sp, "", size=BODY_SIZE)
    p = doc.add_paragraph()
    set_para(p, CENTER, 0, 18, 1.0)
    R(p, title, cn=F_TITLE, size=FRONT_SIZE, bold=True)
    add_anchor(p, anchor)
    base_dir = os.path.dirname(os.path.abspath(SRC))
    max_width = image_max_width_cm()
    for kind, value in picture_page_items(doc, classify((text or '').split('\n'), base_dir=base_dir)):
        if kind=='table':
            add_manuscript_table(doc,value);continue
        if kind == 'img':
            add_image(doc, value[0], value[1], max_width)
            continue
        bp = doc.add_paragraph()
        if kind == 'signature':
            bind_signature_to_previous(bp)
            set_para(bp, RIGHT, 0, BODY_AFTER, BODY_LINE)
            bp.paragraph_format.keep_together = True
            add_body_para(bp, value, size=BODY_SIZE)
        elif kind == 'li':
            add_bullet_para(bp, value)
        elif kind == 'list':
            add_list_para(bp,value)
        elif kind == 'quote':
            add_quote_para(bp, value)
        elif kind == 'h2':
            add_secondary_subtitle(bp, value)
        elif kind == 'h':
            set_para(bp, LEFT, 0, BODY_AFTER, BODY_LINE)
            bp.paragraph_format.keep_with_next = True
            add_subtitle(bp, value)
        elif kind == 'num':
            set_para(bp, LEFT, 0, BODY_AFTER, BODY_LINE)
            R(bp, value, cn=F_BODY, size=BODY_SIZE)
        else:
            set_para(bp, JUSTIFY, 0, BODY_AFTER, BODY_LINE, indent_chars=BODY_INDENT)
            add_body_para(bp, value, size=BODY_SIZE, alt_open=kind=='palt')



def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    doc, sec = new_doc()
    setup_header(sec)
    add_print_margin(sec)
    add_crop_marks(sec)
    data = parse_book()
    articles = [a for ch in data["chapters"] for a in ch["articles"]]
    arts = articles[:LIMIT] if LIMIT else articles
    for idx, a in enumerate(arts):
        build_article(doc, a, idx == 0)
    out = os.path.join(OUT_DIR, f"{NAME}.docx")
    doc.save(out)
    print(f"已生成 {out}")
    print(f"排入 {len(arts)} 篇（共 {len(articles)} 篇）")
    for idx, a in enumerate(arts):
        print(f"  {idx+1}. {a['title']} / {a['author'] or '（无作者）'}  正文 {len(a['items'])} 段")


if __name__ == "__main__":
    main()


def add_appendix_page(doc, intro=None, anchor=None):
    """Centered editable appendix divider; the caller owns its themed section."""
    p = doc.add_paragraph()
    set_para(p, CENTER, 0, 18)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.keep_with_next = bool(intro)
    R(p, '附录', cn=F_CHAPTER_TITLE, size=VOLUME_TITLE_SIZE)
    add_anchor(p, anchor)
    for line in (intro or '').split('\n'):
        if not line.strip():
            continue
        p = doc.add_paragraph()
        set_para(p, CENTER, 0, 6)
        p.paragraph_format.line_spacing = 1.8
        R(p, line, cn=F_CHAPTER_INTRO, size=INTRO_SIZE)
