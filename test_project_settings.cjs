"use strict";
const {test}=require("node:test"),assert=require("node:assert/strict"),fs=require("node:fs"),vm=require("node:vm");
const format=require("../project-format.js");
const html=fs.readFileSync(require("node:path").join(__dirname,"../排版工具.html"),"utf8");
const definitions=html.slice(html.indexOf("const FONT_SUGGEST"),html.indexOf("/* ==================== 本机主题色历史"));
const {groups,defaults}=vm.runInNewContext(definitions+";({groups:GROUPS,defaults:P})");
const make=settings=>({format:format.FORMAT,version:format.VERSION,settings,source:{markdownName:"当妈12年.md"},pdfQuality:"print"});
test("all current settings round trip, including custom text and fonts",()=>{
  const settings={...defaults,bodySize:12,bookColor:"#123456",titlePageText:'一封信\n{{文字}} <文字> "',fontBody:"自定义字体"};
  // Use the real schema, including every newly added control.
  const project=format.normalize(JSON.parse(JSON.stringify(make(settings))),groups);
  for(const group of groups)for(const item of group.items)assert.equal(project.settings[item.k],settings[item.k]);
  assert.equal(project.source.markdownName,"当妈12年.md");assert.equal(project.pdfQuality,"print");
});
test("older projects fill missing controls with defaults and ignore unknown keys",()=>{
  const project=format.normalize(make({bodySize:11,unknownSetting:"ignored"}),groups);
  assert.equal(project.settings.bodySize,11);assert.equal(project.settings.pageW,defaults.pageW);
  assert.equal(Object.hasOwn(project.settings,"unknownSetting"),false);
});

test("poetry projects saved before the 20pt change restore style two",()=>{
  const current='版式二：左对齐·20磅·四行一节';
  for(const poemStyle of ['版式二：左对齐·13磅·四行一节',current]){
    const project=format.normalize(make({...defaults,poemStyle,poemLineSize:11,bodySize:12}),groups);
    assert.equal(project.settings.poemStyle,current);
    assert.equal(project.settings.poemLineSize,11);
    assert.equal(project.settings.bodySize,12);
    assert.equal(format.normalize(make(project.settings),groups).settings.poemStyle,current);
  }
  assert.throws(()=>format.normalize(make({poemStyle:'未知版式'}),groups));
});
test("invalid file, future version and invalid settings fail atomically",()=>{
  for(const data of [null,{}, {...make({}),version:2},make([]),make({bodySize:"12"}),make({pageW:-1}),make({bookColor:'"><script>'}),make({titlePageOn:"false"})])assert.throws(()=>format.normalize(data,groups));
  assert.equal(defaults.bodySize,groups.flatMap(g=>g.items).find(i=>i.k==="bodySize").d);
});
test("all inline scripts compile",()=>{
  for(const match of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi))new vm.Script(match[1]);
});

test("chapter gaps preserve zero, migrate old paper size and drive preview CSS",()=>{
  const p=format.normalize(make({toc1ChapterBefore:0,toc1ChapterAfter:6}),groups);
  assert.equal(p.settings.toc1ChapterBefore,0);assert.equal(p.settings.toc1ChapterAfter,6);
  const old=format.normalize(make({pageW:92,bleed:3,printMargin:10}),groups);
  const scale=118/(484.724*25.4/72);
  assert.equal(old.settings.toc1ChapterBefore,Math.round(20*scale*10)/10);
  assert.equal(old.settings.toc1ChapterAfter,Math.round(17*scale*10)/10);
  assert.ok(html.includes('margin:${P.toc1ChapterBefore}pt 0 ${P.toc1ChapterAfter}pt;'));
});



test("retired simple TOC migrates to reference TOC",()=>{
  const item=groups.flatMap(g=>g.items).find(i=>i.k==='tocStyle');
  assert.ok(!item.opts.some(s=>s.includes('简洁目录')));
  assert.deepEqual(Array.from(item.opts,s=>s.slice(0,3)),['版式一','版式二','版式三']);
  assert.equal(format.normalize(make({tocStyle:'版式一：简洁目录'}),groups).settings.tocStyle,defaults.tocStyle);
});

test("TOC renumbering preserves both legacy and current project layouts",()=>{
  const pairs=[['版式二：分章序号+作者页码','版式一：分章序号+作者页码'],['版式三：年轮枝叶+右侧层级目录','版式二：年轮枝叶+右侧层级目录'],['版式四：竖排章节+标题页码','版式三：竖排章节+标题页码']];
  for(const [old,current] of pairs){
    assert.equal(format.normalize(make({tocStyle:old}),groups).settings.tocStyle,current);
    assert.equal(format.normalize(make({tocStyle:current}),groups).settings.tocStyle,current);
  }
  for(const [func,label] of [['isIllustratedToc','版式二：年轮枝叶+右侧层级目录'],['isVerticalToc','版式三：竖排章节+标题页码']]){
    const source=html.match(new RegExp('function '+func+'\\(\\)\\{[^\\n]+'))[0];
    assert.equal(vm.runInNewContext(source+';'+func+'()',{P:{tocStyle:label}}),true);
  }
});

test("reference TOC spacing changes preview row height while preserving default",()=>{
  const source=html.slice(html.indexOf('function referenceTocRowPitch(){'),html.indexOf('\n}',html.indexOf('function referenceTocRowPitch(){'))+2);
  const P={pageW:140,tocEntrySize:9.5,entrySpacing:1.2};
  const run=()=>vm.runInNewContext(source+';referenceTocRowPitch()',{P,printInset:()=>13});
  const original=run();
  assert.equal(original,Math.max(20*166/(484.724*25.4/72),9.5*1.3));
  P.entrySpacing=1;assert.ok(run()<original);
  P.entrySpacing=2;assert.ok(run()>original);
  assert.ok(html.includes('line-height:${referenceTocRowPitch()}pt;'));
});
