const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../排版工具.html'),'utf8');
const ctx=vm.createContext({P:{bodyEachLine:false,markMode:'保留加粗'},cleanLine:x=>x.trim(),normalizeBodyBold:x=>x,
  readMarkdownTable:()=>null,manuscriptListItem:()=>null,isSignatureDate:()=>false,
  SUB_RE:/^#####(?!#)\s*(?:小标题\s*[:：]?\s*)?(.+)$/,IMG_RE:/^图片：(.+)$/,CAP_RE:/^说明：(.+)$/,MD_IMG_RE:/^!\[(.*?)\]\((.*?)\)$/});
vm.runInContext(source.slice(source.indexOf('function readMarkdownQuote('),source.indexOf('function readArticleMetadata(')),ctx);
vm.runInContext(source.slice(source.indexOf('function normalizeBodyBold('),source.indexOf('function isSignatureDate(')),ctx);
const lines=['普通正文。','','> 第一段**强调**。\\','> 同段第二行。','','> 第二段引用。','>','> 1. 引用中的编号。','','后文。'];
for(const poem of [false,true]){
  const items=ctx.classify(lines,poem);
  assert.deepEqual(JSON.parse(JSON.stringify(items.filter(([kind])=>kind==='quote'))),
    [['quote','第一段**强调**。\n同段第二行。'],['quote','第二段引用。'],['quote','1. 引用中的编号。']]);
}
assert.deepEqual(JSON.parse(JSON.stringify(ctx.classify(['> **第一行','> 第二行**','','后文。'],false))),
  [['quote','**第一行\n第二行**'],['p','后文。']]);
assert.equal(ctx.classify(['> 保留末尾反斜杠\\'],false)[0][1],'保留末尾反斜杠\\');
ctx.renderInline=t=>t.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/\n/g,'<br>');
ctx.groupPictureRuns=x=>x.join('\n');
vm.runInContext(source.slice(source.indexOf('function renderItems('),source.indexOf('function renderArticle(')),ctx);
const html=ctx.renderItems([['quote','引用<script>\n第二行。']]);
assert(html.startsWith('<blockquote class="manuscript-quote">'));
assert(html.includes('&lt;script&gt;<br>第二行。'));
assert(!html.includes('<script>'));
assert(ctx.renderPoems([['quote','诗内引用。']]).includes('class="manuscript-quote"'));
console.log('Quote preview preserves paragraphs, line breaks, poem mode and safe text');
