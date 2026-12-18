"""Isolated per-export adapter for the existing Word typesetter."""
import json, sys
from pathlib import Path

def validate_image_path(path, root):
    """Keep image validation compatible with Python versions before 3.9."""
    target = Path(path).resolve()
    try:
        target.relative_to(Path(root).resolve())
    except ValueError:
        raise ValueError("图片必须位于导入文件夹内：" + str(target)) from None
    if not target.is_file():
        raise ValueError("找不到图片：" + str(target))
    return target

def main():
    # The local server decodes subprocess output as UTF-8 on every Windows locale.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='backslashreplace')
    config = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    import book_full as full
    from docx.shared import RGBColor
    from docx.enum.text import WD_TAB_LEADER
    p = config["params"]
    full.book.APPENDIX_LABEL_ON = p.get('appendixLabelOn',True) is not False
    full.book.APPENDIX_LABEL_SIZE = max(5,min(20,float(p.get('appendixLabelSize',18))))
    full.book.LIST_AFTER = max(0,min(40,float(p.get('listAfter',4))))
    full.book.LIST_INDENT = max(1,min(6,float(p.get('listIndent',2))))
    full.book.TITLE_PAGE_TOP_LINES = max(0,min(30,float(p.get('titlePageTopLines',4))))
    full.book.TITLE_PAGE_ALIGN = {'左对齐':full.book.LEFT,'居中':full.book.CENTER,'右对齐':full.book.RIGHT}.get(p.get('titlePageAlign'),full.book.CENTER)
    full.book.TITLE_PAGE_STYLE = str(p.get('titlePageStyle','版式一：简洁文字'))
    full.book.TITLE_PAGE_REFERENCE_FONT = str(p.get('titlePageReferenceFont','华文行楷'))
    full.book.TITLE_PAGE_REFERENCE_LINES = str(p.get('titlePageReferenceLines',''))
    full.book.TITLE_PAGE_REFERENCE_BG = str(p.get('titlePageReferenceBg','#EEEEFF'))
    full.book.TITLE_PAGE_POSTER_FONT = str(p.get('titlePagePosterFont','黑体'))
    full.book.TITLE_PAGE_POSTER_SIZE = float(p.get('titlePagePosterSize',42))
    full.book.TITLE_PAGE_POSTER_COLOR = str(p.get('titlePagePosterColor','#626262'))
    full.book.VOLUME_INTRO_SIZE = max(6,min(30,float(p.get('volumeIntroSize',12))))
    full.book.CHAPTER1_RULE_ON = p.get('chapter1RuleOn', True) is not False
    full.book.YEAR_SIZE = float(p.get('yearSize', 13))
    full.book.F_YEAR = str(p.get('yearFont', '方正楷体_GBK'))
    for key,attr,default in [('yearRuleW','YEAR_RULE_W',2.56),('yearRulePt','YEAR_RULE_PT',.25),('yearRuleBefore','YEAR_RULE_BEFORE',9.75),('yearRuleAfter','YEAR_RULE_AFTER',17.3),('yearBodyGap','YEAR_BODY_GAP',78)]:
        setattr(full.book,attr,float(p.get(key,default)))
    full.book.TITLE_FIT_PLAN = {(item['kind'], item['text']): item['size']
                               for item in config.get('titleFitPlan', []) if item.get('enabled')}
    full.PAGE_NUMBER_PAD = None  # derive from measured final pagination, including legacy projects
    full.book.DECO_ON = p.get("decoOn", True) is not False
    full.book.BODY_EACH_LINE = p.get("bodyEachLine", False) is True
    mapping = {'volumeNumberSize': 'VOLUME_NUMBER_SIZE', 'volumeTitleSize': 'VOLUME_TITLE_SIZE', 'pageW': 'PAGE_W', 'pageH': 'PAGE_H', 'bleed': 'BLEED_MM', 'printMargin': 'PRINT_MARGIN_MM', 'mTop': 'M_TOP', 'mBot': 'M_BOT', 'mLeft': 'M_LEFT', 'mRight': 'M_RIGHT', 'headerDist': 'HEADER_DIST', 'fTitle': 'F_TITLE', 'fAuthor': 'F_AUTHOR', 'fBody': 'F_BODY', 'fHead': 'F_HEAD', 'fNum': 'F_NUM', 'titleSize': 'TITLE_SIZE', 'titleTopLines': 'TITLE_TOP_LINES', 'titleBodyGapLines': 'TITLE_BODY_GAP_LINES', 'ruleW': 'RULE_W', 'rulePt': 'RULE_PT', 'decoW': 'DECO_W', 'decoH': 'DECO_H', 'decoX': 'DECO_X', 'decoTop': 'DECO_TOP', 'authorSize': 'AUTHOR_SIZE', 'bodySize': 'BODY_SIZE', 'bodyIndent': 'BODY_INDENT', 'bodyAfter': 'BODY_AFTER', 'bodyLine': 'BODY_LINE', 'markColorOn': 'MARK_COLOR_ON', 'widowControl': 'WIDOW_CONTROL', 'keepTogether': 'KEEP_TOGETHER', 'subtitleBold': 'SUBTITLE_BOLD', 'chapterSize': 'CHAPTER_SIZE', 'chapterTopLines': 'CHAPTER_TOP_LINES', 'chapterRuleW': 'CHAPTER_RULE_W', 'chapterRulePt': 'CHAPTER_RULE_PT', 'introSize': 'INTRO_SIZE', 'introBoxW': 'INTRO_BOX_W', 'frontSize': 'FRONT_SIZE', 'frontTopLines': 'FRONT_TOP_LINES', 'captionSize': 'CAPTION_SIZE', 'imgMaxWRatio': 'IMG_MAX_W_RATIO', 'imgBlockOn': 'IMG_BLOCK_ON', 'imgBlockSize': 'IMG_BLOCK_SIZE', 'imgBlockExpose': 'IMG_BLOCK_EXPOSE', 'imgLineOn': 'IMG_LINE_ON', 'imgLineGap': 'IMG_LINE_GAP', 'poemTitleSize': 'POEM_TITLE_SIZE', 'poemTopLines': 'POEM_TOP_LINES', 'poemTitleAfter': 'POEM_TITLE_AFTER', 'poemMetaSize': 'POEM_META_SIZE', 'poemMetaAfter': 'POEM_META_AFTER', 'poemLineSize': 'POEM_LINE_SIZE', 'poemLine': 'POEM_LINE', 'poemStanzaGap': 'POEM_STANZA_GAP', 'headSize': 'HEAD_SIZE', 'numSize': 'NUM_SIZE', 'cropMarks': 'CROP_MARKS', 'cropBlackW': 'CROP_BLACK_W', 'cropWhiteW': 'CROP_WHITE_W'}
    for key, attr in mapping.items():
        if key in p:
            value = p[key]
            default = getattr(full.book, attr)
            if isinstance(default, (int, float)) and not isinstance(default, bool):
                minimum = -100 if key == "decoX" else 0
                if not isinstance(value, (int, float)) or not minimum <= value <= 1000:
                    raise ValueError("无效参数：" + key)
            setattr(full.book, attr, value)
    full.book.POEM_STYLE = str(p.get('poemStyle', '版式一：居中诗句'))
    for key, attr in {"fChapterNumber":"F_CHAPTER_NUMBER", "fChapterTitle":"F_CHAPTER_TITLE", "fChapterIntro":"F_CHAPTER_INTRO"}.items():
        if key in p: setattr(full.book, attr, str(p[key]))
    full.book.IMG_LEADER_LENGTH = max(0, min(120, float(p.get("imgLeaderLength", 15))))
    full.book.IMG_ONLY_PAGE_LIFT_LINES = max(0,min(4,float(p.get("imgOnlyPageLiftLines",2))))
    full.book.IMG_SIDE_EXTEND = max(0,min(25,float(p.get("imgSideExtend",0))))
    full.book.IMG_AFTER = max(0, min(60, float(p.get("imgAfter", 6))))
    full.book.IMG_ALLOW_UPSCALE = bool(p.get("imgAllowUpscale", False))
    full.book.F_BODY_ALT = str(p.get("fBodyAlt", "方正楷体_GBK"))
    full.book.MARK_MODE = "bold" if p.get("markMode") == "保留加粗" else "color"
    full.book.MARK_COLOR_ON = True
    full.book.MARK_COLOR = RGBColor.from_string(str(p.get("markTargetColor", p.get("bookColor", "#DEB887"))).lstrip("#"))
    full.book.BOOK_COLOR = RGBColor.from_string(p["bookColor"].lstrip("#"))
    full.book.TITLE_PAGE_COLOR = (None if p.get("titlePageColorFollowTheme", True) else
                                  RGBColor.from_string(str(p.get("titlePageColor", p["bookColor"])).lstrip("#")))
    full.book.RULE_COLOR = p["ruleColor"].lstrip("#")
    for key, attr, default in [('subtitle2Size','SUBTITLE2_SIZE',9),('subtitle2Before','SUBTITLE2_BEFORE',6),('subtitle2After','SUBTITLE2_AFTER',3)]:
        setattr(full.book, attr, p.get(key, default))
    full.book.SUBTITLE2_COLOR = RGBColor.from_string(str(p.get('subtitle2Color','#000000')).lstrip('#'))
    full.book.SUBTITLE_COLOR = RGBColor.from_string(str(p.get("subtitleColor", "#000000")).lstrip("#"))
    full.book.SUBTITLE_BG_ON = bool(p.get("subtitleBgOn", False))
    full.book.SUBTITLE_BG_COLOR = str(p.get("subtitleBgColor", "#FFF2CC")).lstrip("#")

    if p.get("imgStyle", "").startswith("简洁居中"):
        full.book.IMG_BLOCK_ON = full.book.IMG_LINE_ON = False
    for key, attr in {"tocTitle":"TOC_TITLE", "chapterTocSize":"CHAPTER_TOC_SIZE", "chapterTocBold":"CHAPTER_TOC_BOLD", "articleIndentPt":"ARTICLE_INDENT_PT"}.items():
        if key in p: setattr(full, attr, p[key])
    for key, attr in {"tocTitleSize":"TITLE_SIZE", "tocEntrySize":"ENTRY_SIZE", "entrySpacing":"ENTRY_SPACING", "fTitle":"F_TOC"}.items():
        if key in p: setattr(full.toc, attr, p[key])
    full.toc.ENTRY_LEADER = {"空白":WD_TAB_LEADER.SPACES,"点线":WD_TAB_LEADER.DOTS,"短横线":WD_TAB_LEADER.DASHES}[p.get("tocLeader","空白")]
    full.SRC, full.BOOK_NAME, full.OUT = config["source"], config["name"], config["output"]
    full.TITLE_PAGE = bool(p.get("titlePageOn", True))
    full.TITLE_PAGE_BG_FOLLOW_THEME = bool(p.get('titlePageBgFollowTheme',True))
    full.TITLE_PAGE_FROM_SOURCE = bool(p.get("titlePageFromSource", True))
    full.TITLE_PAGE_TEXT = str(p.get("titlePageText", ""))
    full.TITLE_PAGE_TITLE = str(p.get("titlePageTitle", ""))
    full.TITLE_PAGE_AUTHOR = str(p.get("titlePageAuthor", ""))
    full.TITLE_PAGE_SIZE = max(10, min(72, float(p.get("titlePageSize", 24))))
    full.book.SRC = full.SRC
    # Uploaded manuscripts may reference only uploaded files, never local disk paths.
    root = Path(config["root"]).resolve()
    data = full.book.parse_book()
    if full.TITLE_PAGE:
        title_text=full.TITLE_PAGE_TEXT or ((data.get('title_page') or '') if full.TITLE_PAGE_FROM_SOURCE else '')
        for kind,val in full.book.classify(title_text.split('\n'),base_dir=str(Path(config['source']).parent)):
            if kind=='img':validate_image_path(val[0],root)
    for ch in data["chapters"]:
        for kind,val in full.book.classify((ch.get('intro') or '').split('\n'),base_dir=str(Path(config['source']).parent)):
            if kind=='img':validate_image_path(val[0],root)
        for article in ch["articles"]:
            for kind, val in article["items"]:
                if kind == "img":
                    validate_image_path(val[0], root)
    for front_text in [data.get("preface"), data.get("afterword")] + [item['text'] for ch in data['chapters'] for item in ch.get('summaries', [])] + [item['text'] for item in data.get('appendices', [])]:
        for kind, val in full.book.classify((front_text or '').split('\n'), base_dir=str(Path(config["source"]).parent)):
            if kind == "img":
                validate_image_path(val[0], root)
    from word_styles import install_styles
    style_params = dict(p)
    if not any(ch["title"] is not None for ch in data["chapters"]):
        style_params["chapterStyle"] = "版式一"
    install_styles(full, style_params, config.get("chapterArtwork", []))
    full.tempfile.gettempdir = lambda: config["root"]
    full.main()

if __name__ == "__main__": main()
