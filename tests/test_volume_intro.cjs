const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
const html=fs.readFileSync(require('node:path').join(__dirname,'../排版工具.html'),'utf8');
const context=vm.createContext({PREFACE_KEYS:['前言'],AFTERWORD_KEYS:['后记'],classify:lines=>lines.filter(Boolean).map(s=>['p',s]),
  esc:s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')});
vm.runInContext(html.slice(html.indexOf('function readArticleMetadata('),html.indexOf('/* ==================== 文件与图片')),context);
vm.runInContext(html.slice(html.indexOf('function renderVolumePage('),html.indexOf('function splitChapterHeading(')),context);

test('volume intro is distinct from chapter intro, including quotes and labels',()=>{
  const data=context.parseBook('## 卷一 来路\n> **卷引言：** 回望来时的路。\n> 第二行。\n### 第一章\n引言：本章内容。\n#### 文章一\n正文一。\n## 卷二 远方\n卷页引言：向前走。\n#### 文章二\n作者：作者乙\n正文二。');
  assert.equal(data.volumes[0].intro,'回望来时的路。\n第二行。');
  assert.equal(data.volumes[1].intro,'向前走。');
  assert.equal(data.chapters[0].intro,'本章内容。');
  assert.equal(data.chapters[1].articles[0].author,'作者乙');
});
test('empty intro produces no extra block; line breaks and text are preserved',()=>{
  const volume={id:0,number:'卷一',title:'来路'};
  assert.ok(!context.renderVolumePage(volume).includes('volume-intro'));
  const rendered=context.renderVolumePage({...volume,intro:'第一行<文字>\n\n第二行'},' break-right');
  assert.equal((rendered.match(/class="volume-intro-line"/g)||[]).length,3);
  assert.ok(rendered.includes('第一行&lt;文字&gt;'));
  assert.ok(rendered.indexOf('volume-name')<rendered.indexOf('volume-intro'));
  assert.ok(rendered.includes('data-toc-key="v0"'));
  assert.ok(html.includes('font-size:${P.volumeIntroSize}pt; line-height:1.5; text-align:center;'));
});
test('unlabelled prose beginning with the word intro is preserved',()=>{
  assert.equal(context.readVolumeIntro(['引言本身也是故事的一部分。','### 第一章'],0).intro,'引言本身也是故事的一部分。');
});
test('divider headings preserve source names and never synthesize a volume number',()=>{
  for(const [label,number,title] of [['上篇 回望','上篇','回望'],['下篇：远方','下篇','远方'],['上篇','上篇',''],['第一部分 | 成长','第一部分','成长'],['成长纪事','','成长纪事']]){
    const data=context.parseBook(`## ${label}\n篇引言：继续向前。\n#### 文章\n正文。`);
    assert.equal(data.volumes[0].number,number);
    assert.equal(data.volumes[0].title,title);
    assert.equal(data.volumes[0].label,label);
    assert.equal(data.volumes[0].intro,'继续向前。');
    const page=context.renderVolumePage(data.volumes[0]);
    assert.ok(!page.includes('卷'));
    assert.equal(page.includes('class="volume-number"'),!!number);
    assert.equal(page.includes('class="volume-name"'),!!title);
    assert.ok(page.includes('data-toc-key="v0"'));
    assert.ok(!context.renderTocVolume(data.volumes[0]).includes('<span class="toc-volume-number"></span>'));
    context.P={pad:3,tocTitle:'目录',tocEntrySize:9.5,pageW:148,pageH:210};
    for(const render of [context.renderReferenceToc,context.renderIllustratedToc,context.renderVerticalToc]){
      const toc=render(data);
      assert.ok(!toc.includes('卷'));
      assert.ok(toc.includes(title||number));
      assert.ok(!toc.includes('<span class="toc-illustrated-volume-number"></span>'));
    }
  }
});
